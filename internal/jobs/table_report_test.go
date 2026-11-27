package jobs

import (
	"bytes"
	"encoding/json"
	"errors"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"

	"officeroutines/internal/officecli"
)

func TestTableReportPreviewLocatesUnmatchedSource(t *testing.T) {
	root := t.TempDir()
	t.Setenv("OFRT_OFFICECLI", filepath.Join(root, "unavailable"))
	workbook := filepath.Join(root, "working.xlsx")
	original := reportBook(t, workbook, "Manager's note", false)
	inputs := filepath.Join(root, "exports")
	if err := os.Mkdir(inputs, 0o700); err != nil {
		t.Fatal(err)
	}
	matched := filepath.Join(inputs, "north.csv")
	missing := filepath.Join(inputs, "south.CSV")
	writeReportFixture(t, matched, []byte("\ufeffitem,units,branch\n007,15,north\n"))
	writeReportFixture(t, missing, []byte("units,item\n12,090\n"))
	info, err := InspectTableReport(t.Context(), inputs, workbook, ReportWorkbookInput{})
	if err != nil || !slices.Equal(info.Headers, []string{"item", "units"}) || len(info.Tables) != 1 ||
		info.Tables[0].Name != "Stock" || !slices.Equal(info.Tables[0].Columns, []string{"SKU", "Units", "Notes"}) {
		t.Fatalf("report discovery = %+v, %v", info, err)
	}
	options := Options{JobPath: reportJobFixture(t, root, "refresh"), OutputPath: filepath.Join(root, "result.xlsx")}
	preview, err := PreviewTableReport(t.Context(), options)
	if err != nil || preview.InputRows != 2 || preview.MatchedRows != 1 || preview.ChangedCells != 1 ||
		len(preview.Changes) != 1 || len(preview.Unmatched) != 1 {
		t.Fatalf("preview = %+v, %v", preview, err)
	}
	change, unmatched := preview.Changes[0], preview.Unmatched[0]
	if change.Cell != "B2" || change.Before != "5" || change.After != "15" ||
		change.Source.File != matched || change.Source.Row != 2 || unmatched.File != missing || unmatched.Row != 2 {
		t.Fatalf("preview did not identify the source records: %+v", preview)
	}
	if _, err := Run(t.Context(), options, nil, ""); err == nil || !strings.Contains(err.Error(), "missing 1 update keys") {
		t.Fatalf("execution accepted an unmatched source row: %v", err)
	}
	if _, err := os.Stat(options.OutputPath); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("preview or failed run left an output: %v", err)
	}
	if !bytes.Equal(original, readReportFixture(t, workbook)) {
		t.Fatal("preview or failed run changed the workbook")
	}
}

func TestTableReportModesKeepTheirStartingWorkbook(t *testing.T) {
	if _, err := officecli.Resolve(); err != nil {
		t.Skipf("OfficeCLI unavailable: %v", err)
	}
	root := t.TempDir()
	master := filepath.Join(root, "working.xlsx")
	latest := filepath.Join(root, "latest.xlsx")
	masterBytes := reportBook(t, master, "Master note", false)
	latestBytes := reportBook(t, latest, "Current note", true)
	inputs := filepath.Join(root, "next batch")
	if err := os.Mkdir(inputs, 0o700); err != nil {
		t.Fatal(err)
	}
	writeReportFixture(t, filepath.Join(inputs, "stock.csv"), []byte("units,item\n16,007\n"))
	check := func(options Options, expected map[string]string) {
		t.Helper()
		receipt, err := Run(t.Context(), options, nil, "")
		if err != nil || receipt.Rows != 1 || receipt.OfficeCLICalls != 1 {
			t.Fatalf("report run = %+v, %v", receipt, err)
		}
		book, err := excelize.OpenFile(options.OutputPath)
		if err != nil {
			t.Fatal(err)
		}
		defer book.Close()
		for cell, value := range expected {
			if got, err := book.GetCellValue("Sheet1", cell); err != nil || got != value {
				t.Fatalf("%s %s = %q, %v; want %q", options.OutputPath, cell, got, err, value)
			}
		}
	}
	template := Options{
		JobPath: reportJobFixture(t, root, "template"), InputDirectory: inputs,
		OutputPath: filepath.Join(root, "new from master.xlsx"),
	}
	override := template
	override.ReportPath = latest
	if _, err := Run(t.Context(), override, nil, ""); err == nil || !strings.Contains(err.Error(), "only existing-report jobs") {
		t.Fatalf("template accepted a replacement workbook: %v", err)
	}
	check(template, map[string]string{"A2": "007", "B2": "16", "C2": "Master note", "B3": "9", "E1": "Outside table"})
	refresh := Options{
		JobPath: reportJobFixture(t, root, "refresh"), InputDirectory: inputs, ReportPath: latest,
		OutputPath: filepath.Join(root, "updated working copy.xlsx"),
	}
	check(refresh, map[string]string{"A3": "007", "B3": "16", "C3": "Current note", "B2": "9", "E1": "Outside table"})
	published := readReportFixture(t, refresh.OutputPath)
	if _, err := Run(t.Context(), refresh, nil, ""); !errors.Is(err, os.ErrExist) {
		t.Fatalf("repeat accepted an existing output path: %v", err)
	}
	if !bytes.Equal(masterBytes, readReportFixture(t, master)) || !bytes.Equal(latestBytes, readReportFixture(t, latest)) ||
		!bytes.Equal(published, readReportFixture(t, refresh.OutputPath)) {
		t.Fatal("a run changed an existing workbook")
	}
}

func reportBook(t *testing.T, path, note string, reorder bool) []byte {
	t.Helper()
	book := excelize.NewFile()
	defer book.Close()
	rows := [][]any{{"SKU", "Units", "Notes"}, {"007", 5, note}, {"B21", 9, "Keep"}}
	if reorder {
		rows[1], rows[2] = rows[2], rows[1]
	}
	for i, row := range rows {
		cell, err := excelize.CoordinatesToCellName(1, i+1)
		if err != nil {
			t.Fatal(err)
		}
		if err := book.SetSheetRow("Sheet1", cell, &row); err != nil {
			t.Fatal(err)
		}
	}
	if err := book.SetCellStr("Sheet1", "E1", "Outside table"); err != nil {
		t.Fatal(err)
	}
	if err := book.AddTable("Sheet1", &excelize.Table{Name: "Stock", Range: "A1:C3"}); err != nil {
		t.Fatal(err)
	}
	if err := book.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	return readReportFixture(t, path)
}

func reportJobFixture(t *testing.T, root, mode string) string {
	t.Helper()
	spec := tableReportSpec{
		Version: 1, Kind: tableReportKind, Mode: mode, Base: "working.xlsx", Inputs: "exports", Table: "Stock",
		Key:    reportMapping{Source: "item", Target: "SKU", Type: "text"},
		Values: []reportMapping{{Source: "units", Target: "Units", Type: "integer"}},
	}
	payload, err := json.Marshal(spec)
	if err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(root, mode+".json")
	writeReportFixture(t, path, payload)
	return path
}

func readReportFixture(t *testing.T, path string) []byte {
	t.Helper()
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	return data
}

func writeReportFixture(t *testing.T, path string, data []byte) {
	t.Helper()
	if err := os.WriteFile(path, data, 0o600); err != nil {
		t.Fatal(err)
	}
}

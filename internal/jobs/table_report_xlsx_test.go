package jobs

import (
	"bytes"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

func TestReportReusesNamedTableInputAcrossWorkbooks(t *testing.T) {
	root := t.TempDir()
	master := filepath.Join(root, "master.xlsx")
	makeFillTemplate(t, master, false)
	first := filepath.Join(root, "April.xlsx")
	second := filepath.Join(root, "May.xlsx")
	makeReportSource(t, first, "April sales", "Incoming", []string{"0001", "0002"}, false)
	makeReportSource(t, second, "Moved rows", "Incoming", []string{"0003", "0004", "0005"}, true)
	masterBefore := readReportFixture(t, master)
	firstBefore, secondBefore := readReportFixture(t, first), readReportFixture(t, second)

	discovered, err := InspectTableReport(t.Context(), first, master, ReportWorkbookInput{})
	if err != nil || len(discovered.Headers) != 0 || !slices.ContainsFunc(discovered.SourceChoices, func(option reportWorkbookChoice) bool {
		return option.Selection.Table == "Incoming"
	}) {
		t.Fatalf("workbook discovery = %+v, %v", discovered, err)
	}
	selection := ReportWorkbookInput{Table: "Incoming"}
	selected, err := InspectTableReport(t.Context(), first, master, selection)
	if err != nil || selected.SourceIssue != "" || !slices.Equal(selected.Headers, []string{"item", "units"}) {
		t.Fatalf("table inspection = %+v, %v", selected, err)
	}

	job := writeWorkbookInputJob(t, root, first, selection)
	for _, run := range []struct {
		input, source, sheet string
		keys                 []string
	}{
		{"", first, "April sales", []string{"0001", "0002"}},
		{second, second, "Moved rows", []string{"0003", "0004", "0005"}},
	} {
		options := Options{JobPath: job, InputDirectory: run.input, OutputPath: filepath.Join(root, run.sheet+" result.xlsx")}
		preview, err := PreviewTableReport(t.Context(), options)
		if err != nil || preview.ResultRows == nil || *preview.ResultRows != len(run.keys) || len(preview.Changes) == 0 {
			t.Fatalf("preview = %+v, %v", preview, err)
		}
		change := preview.Changes[0]
		if change.Source.File != run.source || change.Source.Sheet != run.sheet || change.Source.Row != 5 || change.After != run.keys[0] {
			t.Fatalf("wrong preview provenance or value: %+v", change)
		}
		receipt, err := Run(t.Context(), options, nil, "")
		if err != nil || receipt.Rows != len(run.keys) || receipt.Reads.WorksheetReads != 1 {
			t.Fatalf("workbook fill = %+v, %v", receipt, err)
		}
		book, err := excelize.OpenFile(options.OutputPath)
		if err != nil {
			t.Fatal(err)
		}
		for i, key := range run.keys {
			if actual, err := book.GetCellValue("Sheet1", fmt.Sprintf("B%d", i+3)); err != nil || actual != key {
				t.Errorf("filled key = %q, %v; want %q", actual, err, key)
			}
		}
		if err := book.Close(); err != nil {
			t.Fatal(err)
		}
	}
	if !bytes.Equal(masterBefore, readReportFixture(t, master)) ||
		!bytes.Equal(firstBefore, readReportFixture(t, first)) ||
		!bytes.Equal(secondBefore, readReportFixture(t, second)) {
		t.Fatal("report run changed a source workbook or the template")
	}
}

func TestReportWorksheetInputAndMissingTable(t *testing.T) {
	root := t.TempDir()
	master := filepath.Join(root, "master.xlsx")
	makeFillTemplate(t, master, false)
	source := filepath.Join(root, "sales.xlsx")
	makeReportSource(t, source, "Regional data", "Replacement", []string{"0002"}, false)

	selection := ReportWorkbookInput{Sheet: "Summary"}
	selected, err := InspectTableReport(t.Context(), source, master, selection)
	if err != nil || selected.SourceIssue != "" || !slices.Equal(selected.Headers, []string{"item", "units"}) {
		t.Fatalf("worksheet inspection = %+v, %v", selected, err)
	}
	job := writeWorkbookInputJob(t, root, source, selection)
	preview, err := PreviewTableReport(t.Context(), Options{JobPath: job})
	if err != nil || preview.ResultRows == nil || *preview.ResultRows != 1 || len(preview.Changes) != 2 ||
		preview.Changes[0].After != "summary row" || preview.Changes[0].Source.Sheet != "Summary" ||
		preview.Changes[0].Source.Row != 2 {
		t.Fatalf("worksheet preview = %+v, %v", preview, err)
	}

	selected, err = InspectTableReport(t.Context(), source, master, ReportWorkbookInput{Sheet: "Regional data"})
	if err != nil || selected.SourceIssue == "" || len(selected.Headers) != 0 {
		t.Fatalf("worksheet without a first-row header = %+v, %v", selected, err)
	}

	missing := ReportWorkbookInput{Table: "Incoming"}
	selected, err = InspectTableReport(t.Context(), source, master, missing)
	if err != nil || !strings.Contains(selected.SourceIssue, "missing") || len(selected.Headers) != 0 ||
		len(selected.SourceChoices) == 0 {
		t.Fatalf("stale table selection = %+v, %v", selected, err)
	}
	job = writeWorkbookInputJob(t, root, source, missing)
	output := filepath.Join(root, "blocked.xlsx")
	if _, err := Run(t.Context(), Options{JobPath: job, OutputPath: output}, nil, ""); err == nil ||
		!strings.Contains(err.Error(), "named Excel table") {
		t.Fatalf("missing source table fell back to another source: %v", err)
	}
	if _, err := os.Stat(output); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("failed report published a workbook: %v", err)
	}
}

func makeReportSource(t *testing.T, path, sheet, table string, keys []string, reorder bool) {
	t.Helper()
	book := excelize.NewFile()
	defer book.Close()
	if err := book.SetSheetName("Sheet1", "Summary"); err != nil {
		t.Fatal(err)
	}
	summaryHeaders, summary := []any{"item", "units"}, []any{"summary row", 999}
	if err := book.SetSheetRow("Summary", "A1", &summaryHeaders); err != nil {
		t.Fatal(err)
	}
	if err := book.SetSheetRow("Summary", "A2", &summary); err != nil {
		t.Fatal(err)
	}
	if _, err := book.NewSheet(sheet); err != nil {
		t.Fatal(err)
	}
	rows := [][]any{{"item", "units"}}
	for i, key := range keys {
		rows = append(rows, []any{key, i + 5})
	}
	for i, row := range rows {
		if reorder {
			row[0], row[1] = row[1], row[0]
		}
		if err := book.SetSheetRow(sheet, fmt.Sprintf("D%d", 4+i), &row); err != nil {
			t.Fatal(err)
		}
	}
	if err := book.AddTable(sheet, &excelize.Table{Name: table, Range: fmt.Sprintf("D4:E%d", 4+len(keys))}); err != nil {
		t.Fatal(err)
	}
	if err := book.SetCellStr(sheet, fmt.Sprintf("D%d", 6+len(keys)), "outside the source table"); err != nil {
		t.Fatal(err)
	}
	if err := book.SaveAs(path); err != nil {
		t.Fatal(err)
	}
}

func writeWorkbookInputJob(t *testing.T, root, input string, selection ReportWorkbookInput) string {
	t.Helper()
	spec := tableReportSpec{
		Version: 1, Kind: tableReportKind, Mode: "fill", Base: "master.xlsx", Inputs: filepath.Base(input),
		WorkbookInput: &selection, Table: "Stock",
		Values: []reportMapping{{Source: "item", Target: "SKU", Type: "text"}, {Source: "units", Target: "Units", Type: "integer"}},
	}
	body, err := json.Marshal(spec)
	if err != nil {
		t.Fatal(err)
	}
	job := filepath.Join(root, "workbook-report.json")
	writeReportFixture(t, job, body)
	return job
}

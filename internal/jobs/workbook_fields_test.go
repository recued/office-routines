package jobs

import (
	"bytes"
	"encoding/json"
	"errors"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"

	"officeroutines/internal/filescope"
	"officeroutines/internal/pipeline"
)

func TestFillExcelFieldsAndTableInOneCopy(t *testing.T) {
	root := t.TempDir()
	master := filepath.Join(root, "invoice.xlsx")
	makeFillTemplate(t, master, false)
	book, err := excelize.OpenFile(master)
	if err != nil {
		t.Fatal(err)
	}
	if err := book.MergeCell("Sheet1", "A1", "E1"); err != nil {
		t.Fatal(err)
	}
	if err := book.SetCellStr("Sheet1", "A1", "Invoice for {{customer}} · {{code}}"); err != nil {
		t.Fatal(err)
	}
	if err := book.SetDefinedName(&excelize.DefinedName{Name: "CustomerName", RefersTo: "Sheet1!$G$1"}); err != nil {
		t.Fatal(err)
	}
	currency := `"$"#,##0.00`
	style, err := book.NewStyle(&excelize.Style{CustomNumFmt: &currency})
	if err != nil {
		t.Fatal(err)
	}
	if style == 0 {
		t.Fatal("fixture needs a currency style")
	}
	if err := book.SetCellStyle("Sheet1", "H1", "H1", style); err != nil {
		t.Fatal(err)
	}
	if err := book.SetCellFormula("Sheet1", "I1", "H1*2"); err != nil {
		t.Fatal(err)
	}
	if err := book.Save(); err != nil {
		t.Fatal(err)
	}
	if err := book.Close(); err != nil {
		t.Fatal(err)
	}
	original := readReportFixture(t, master)
	inputs := filepath.Join(root, "exports")
	if err := os.Mkdir(inputs, 0o700); err != nil {
		t.Fatal(err)
	}
	writeReportFixture(t, filepath.Join(inputs, "items.csv"), []byte("sku,units\n019,3\n020,5\n021,7\n"))
	spec := tableReportSpec{Version: 1, Kind: tableReportKind, Mode: "fill", Base: master,
		Inputs: inputs, Table: "Stock",
		Values: []reportMapping{{Source: "sku", Target: "SKU", Type: "text"}, {Source: "units", Target: "Units", Type: "integer"}},
		Fields: []pipeline.WorkbookField{
			{Name: "CustomerName", Source: "customer"},
			{Worksheet: "Sheet1", Cell: "A1", Interpolate: true},
			{Worksheet: "Sheet1", Cell: "H1", Source: "amount", Type: "decimal", Scale: 2},
			{Worksheet: "Sheet1", Cell: "F3", Source: "code"},
			{Worksheet: "Sheet1", Cell: "B10", Source: "approved", Type: "boolean"},
		},
		FieldValues: map[string]string{"customer": "=Acme & Co _x0041_", "code": "019", "amount": "42.50", "approved": "true"},
	}
	jobPath := writeFieldJob(t, filepath.Join(root, "invoice.job.json"), spec)
	options := Options{JobPath: jobPath, OutputPath: filepath.Join(root, "filled.xlsx")}
	preview, err := PreviewTableReport(t.Context(), options)
	if err != nil || preview.FieldCells != 5 || preview.ResultRows == nil || *preview.ResultRows != 3 ||
		preview.ChangedCells != 11 || preview.Changes[1].Before != "Invoice for {{customer}} · {{code}}" ||
		preview.Changes[1].After != "Invoice for =Acme & Co _x0041_ · 019" {
		t.Fatalf("preview = %+v, %v", preview, err)
	}
	if _, err := os.Stat(options.OutputPath); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("preview published a result: %v", err)
	}
	result, err := Run(t.Context(), options, nil, "")
	if err != nil || result.Rows != 3 || result.OfficeCLICalls != 0 {
		t.Fatalf("fill = %+v, %v", result, err)
	}
	copied, err := excelize.OpenFile(options.OutputPath)
	if err != nil {
		t.Fatal(err)
	}
	defer copied.Close()
	for address, want := range map[string]string{
		"A1": "Invoice for =Acme & Co _x0041_ · 019", "G1": "=Acme & Co _x0041_", "H1": "42.50",
		"F3": "019", "B10": "1", "B3": "019", "C5": "7", "F6": "Neighbor", "B8": "Footer",
	} {
		actual, err := copied.GetCellValue("Sheet1", address, excelize.Options{RawCellValue: true})
		if err != nil || actual != want {
			t.Fatalf("%s = %q, %v; want %q", address, actual, err, want)
		}
	}
	if kind, _ := copied.GetCellType("Sheet1", "G1"); kind != excelize.CellTypeInlineString {
		t.Fatalf("customer cell type = %v", kind)
	}
	if formula, _ := copied.GetCellFormula("Sheet1", "G1"); formula != "" {
		t.Fatalf("entered text became a formula: %q", formula)
	}
	if got, _ := copied.GetCellStyle("Sheet1", "H1"); got != style {
		t.Fatalf("number style = %d, want %d", got, style)
	}
	if formula, _ := copied.GetCellFormula("Sheet1", "I1"); formula != "H1*2" {
		t.Fatalf("unmapped formula = %q", formula)
	}
	merges, err := copied.GetMergeCells("Sheet1")
	if err != nil || len(merges) != 1 || merges[0].GetEndAxis() != "E1" {
		t.Fatalf("merged title = %+v, %v", merges, err)
	}
	if !bytes.Equal(original, readReportFixture(t, master)) {
		t.Fatal("fill changed the original template")
	}

	for _, rejection := range []struct {
		name, cell, message string
	}{
		{"table growth", "C6", "would overlap template field"},
		{"formula", "I1", "would replace a formula"},
		{"duplicate destination", "G1", "mapped twice"},
		{"merged non-anchor", "B1", "inside a merged region"},
	} {
		t.Run(rejection.name, func(t *testing.T) {
			invalid := spec
			invalid.Fields = append(append([]pipeline.WorkbookField{}, spec.Fields...), pipeline.WorkbookField{
				Worksheet: "Sheet1", Cell: rejection.cell, Source: "customer",
			})
			writeFieldJob(t, jobPath, invalid)
			options.OutputPath = filepath.Join(root, "blocked.xlsx")
			if _, err := PreviewTableReport(t.Context(), options); err == nil || !strings.Contains(err.Error(), rejection.message) {
				t.Fatalf("preview failed to protect the destination: %v", err)
			}
			if _, err := Run(t.Context(), options, nil, ""); err == nil || !strings.Contains(err.Error(), rejection.message) {
				t.Fatalf("run failed to protect the destination: %v", err)
			}
			if _, err := os.Stat(options.OutputPath); !errors.Is(err, os.ErrNotExist) {
				t.Fatalf("failed fill published an output: %v", err)
			}
		})
	}
}

func TestFillExcelFieldsFromAChosenRecord(t *testing.T) {
	root := t.TempDir()
	master := filepath.Join(root, "blank.xlsx")
	book := excelize.NewFile()
	dateStyle, err := book.NewStyle(&excelize.Style{NumFmt: 14})
	if err != nil {
		t.Fatal(err)
	}
	if err := book.SetCellStyle("Sheet1", "C3", "C3", dateStyle); err != nil {
		t.Fatal(err)
	}
	if err := book.SaveAs(master); err != nil {
		t.Fatal(err)
	}
	book.Close()

	source := filepath.Join(root, "records.xlsx")
	book = excelize.NewFile()
	system := true
	if err := book.SetWorkbookProps(&excelize.WorkbookPropsOptions{Date1904: &system}); err != nil {
		t.Fatal(err)
	}
	for address, values := range map[string][]any{
		"B3": {"Name", "Date"}, "B4": {"First", 44800}, "B5": {"Second", 44801},
	} {
		if err := book.SetSheetRow("Sheet1", address, &values); err != nil {
			t.Fatal(err)
		}
	}
	if err := book.AddTable("Sheet1", &excelize.Table{Range: "B3:C5", Name: "Records"}); err != nil {
		t.Fatal(err)
	}
	if err := book.SaveAs(source); err != nil {
		t.Fatal(err)
	}
	book.Close()

	spec := tableReportSpec{Version: 1, Kind: tableReportKind, Mode: "fill",
		Fields: []pipeline.WorkbookField{
			{Worksheet: "Sheet1", Cell: "B2", Source: "Name"},
			{Worksheet: "Sheet1", Cell: "C3", Source: "Date", Type: "date"},
		},
		FieldSource: &reportFieldSource{documentSource: documentSource{File: source, Table: "Records"}, Row: 5},
	}
	job := filepath.Join(root, "chosen-record.job.json")
	request, err := json.Marshal(map[string]any{"action": "report-save", "path": job, "draft": spec})
	if err != nil {
		t.Fatal(err)
	}
	if _, err := RunWorkbookPane(t.Context(), master, request); err != nil {
		t.Fatal(err)
	}
	opened, err := openPaneJob(job)
	if err != nil {
		t.Fatal(err)
	}
	if saved := opened.(tableReportSpec); saved.Inputs != "" || saved.FieldSource.File != source || saved.FieldSource.Row != 5 {
		t.Fatalf("loaded job = %+v", saved)
	}
	options := Options{JobPath: job, OutputPath: filepath.Join(root, "filled.xlsx")}
	preview, err := PreviewTableReport(t.Context(), options)
	if err != nil || preview.FieldCells != 2 || preview.Changes[0].Source.Row != 5 || preview.Changes[0].After != "Second" {
		t.Fatalf("preview = %+v, %v", preview, err)
	}
	scope, err := filescope.New([]string{root})
	if err != nil {
		t.Fatal(err)
	}
	result, err := Run(scope.Context(t.Context()), options, nil, "")
	if err != nil || result.Rows != 1 || result.Reads.SourceReads != 1 {
		t.Fatalf("fill = %+v, %v", result, err)
	}
	copied, err := excelize.OpenFile(options.OutputPath)
	if err != nil {
		t.Fatal(err)
	}
	defer copied.Close()
	if value, _ := copied.GetCellValue("Sheet1", "B2"); value != "Second" {
		t.Fatalf("selected name = %q", value)
	}
	if serial, _ := copied.GetCellValue("Sheet1", "C3", excelize.Options{RawCellValue: true}); serial != "46263" {
		t.Fatalf("date converted to serial %q, want 46263", serial)
	}
	if got, _ := copied.GetCellStyle("Sheet1", "C3"); got != dateStyle {
		t.Fatalf("date style = %d, want %d", got, dateStyle)
	}

	spec.Base, spec.FieldSource.Row = master, 0
	writeFieldJob(t, job, spec)
	options.OutputPath = filepath.Join(root, "ambiguous.xlsx")
	if _, err := Run(t.Context(), options, nil, ""); err == nil || !strings.Contains(err.Error(), "choose a source row") {
		t.Fatalf("ambiguous row accepted: %v", err)
	}
	if _, err := os.Stat(options.OutputPath); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("ambiguous rows produced a workbook: %v", err)
	}
}

func writeFieldJob(t *testing.T, path string, spec tableReportSpec) string {
	t.Helper()
	payload, err := json.Marshal(spec)
	if err != nil {
		t.Fatal(err)
	}
	writeReportFixture(t, path, payload)
	return path
}

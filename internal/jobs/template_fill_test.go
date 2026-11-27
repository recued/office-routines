package jobs

import (
	"archive/zip"
	"bytes"
	"encoding/json"
	"errors"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

func TestFillTemplateFromChangingData(t *testing.T) {
	root := t.TempDir()
	t.Setenv("OFRT_OFFICECLI", filepath.Join(root, "unavailable"))
	base := filepath.Join(root, "master.xlsx")
	style := makeFillTemplate(t, base, false)
	original := readReportFixture(t, base)
	inputs := filepath.Join(root, "exports")
	if err := os.Mkdir(inputs, 0o700); err != nil {
		t.Fatal(err)
	}
	csv := filepath.Join(inputs, "sales.csv")
	writeReportFixture(t, csv, []byte("sku,units\n0007,12\n0007,9\n=sample,7\n"))
	options := Options{JobPath: writeFillJob(t, root), OutputPath: filepath.Join(root, "filled.xlsx")}
	preview, err := PreviewTableReport(t.Context(), options)
	if err != nil || preview.ResultRows == nil || *preview.ResultRows != 3 ||
		preview.PreviousRows == nil || *preview.PreviousRows != 2 || len(preview.Changes) != 6 ||
		preview.Changes[0].Cell != "B3" || preview.Changes[0].Source.Row != 2 {
		t.Fatalf("preview = %+v, %v", preview, err)
	}
	if _, err := os.Stat(options.OutputPath); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("preview published an output: %v", err)
	}
	check := func(rows int, tableRange string, cells, formulas map[string]string) {
		t.Helper()
		receipt, err := Run(t.Context(), options, nil, "")
		if err != nil || receipt.Rows != rows || receipt.OfficeCLICalls != 0 {
			t.Fatalf("fill = %+v, %v", receipt, err)
		}
		book, err := excelize.OpenFile(options.OutputPath)
		if err != nil {
			t.Fatal(err)
		}
		defer book.Close()
		for key, want := range cells {
			if got, err := book.GetCellValue("Sheet1", key); err != nil || got != want {
				t.Fatalf("%s = %q, %v; want %q", key, got, err, want)
			}
		}
		for key, want := range formulas {
			if got, err := book.GetCellFormula("Sheet1", key); err != nil || got != want {
				t.Fatalf("formula %s = %q, %v; want %q", key, got, err, want)
			}
		}
		tables, err := book.GetTables("Sheet1")
		if err != nil || len(tables) != 1 || tables[0].Range != tableRange || tables[0].StyleName != "TableStyleMedium2" {
			t.Fatalf("table = %+v, %v", tables, err)
		}
		if got, err := book.GetCellStyle("Sheet1", "C3"); err != nil || got != style {
			t.Fatalf("sample style = %d, %v; want %d", got, err, style)
		}
	}
	check(3, "B2:E6",
		map[string]string{"B3": "0007", "B4": "0007", "B5": "=sample", "C5": "7", "E3": "", "B6": "Totals", "F6": "Neighbor", "B8": "Footer"},
		map[string]string{"B5": "", "D4": "C4*2", "D5": "C5*2", "D6": "SUM(D3:D5)+SUM('Rates sheet'!D3:D4)"})
	writeReportFixture(t, csv, []byte("sku,units\n0008,17\n"))
	options.OutputPath = filepath.Join(root, "smaller.xlsx")
	check(1, "B2:E4",
		map[string]string{"B3": "0008", "C3": "17", "B4": "Totals", "B5": "", "D5": "", "F6": "Neighbor", "B8": "Footer"},
		map[string]string{"D3": "C3*2", "D4": "SUM(D3:D3)+SUM('Rates sheet'!D3:D4)", "D5": ""})
	writeReportFixture(t, csv, []byte("sku,units\n"+strings.Repeat("0007,1\n", 5)))
	options.OutputPath = filepath.Join(root, "blocked.xlsx")
	if _, err := Run(t.Context(), options, nil, ""); err == nil || !strings.Contains(err.Error(), "overwrite B8") {
		t.Fatalf("fill did not protect the footer: %v", err)
	}
	if _, err := os.Stat(options.OutputPath); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("failed fill published a workbook: %v", err)
	}
	if !bytes.Equal(original, readReportFixture(t, base)) {
		t.Fatal("fill changed the master template")
	}
}

func TestFillBlankTemplateWithDeclaredCalculatedColumn(t *testing.T) {
	root := t.TempDir()
	base := filepath.Join(root, "master.xlsx")
	makeFillTemplate(t, base, true)
	inputs := filepath.Join(root, "exports")
	if err := os.Mkdir(inputs, 0o700); err != nil {
		t.Fatal(err)
	}
	writeReportFixture(t, filepath.Join(inputs, "sales.csv"), []byte("sku,units\n0003,3\n0004,4\n"))
	options := Options{JobPath: writeFillJob(t, root), OutputPath: filepath.Join(root, "filled.xlsx")}
	if _, err := Run(t.Context(), options, nil, ""); err != nil {
		t.Fatal(err)
	}
	book, err := excelize.OpenFile(options.OutputPath)
	if err != nil {
		t.Fatal(err)
	}
	defer book.Close()
	if got, err := book.GetCellFormula("Sheet1", "D4"); err != nil || got != "Stock[[#This Row],[Units]]*2" {
		t.Fatalf("declared formula was not filled: %q, %v", got, err)
	}
	archive, err := zip.OpenReader(options.OutputPath)
	if err != nil {
		t.Fatal(err)
	}
	defer archive.Close()
	part, err := archive.Open("xl/tables/table1.xml")
	if err != nil {
		t.Fatal(err)
	}
	defer part.Close()
	table, err := io.ReadAll(part)
	if err != nil || !bytes.Contains(table, []byte(`<autoFilter ref="B2:E4"`)) {
		t.Fatalf("filter did not follow the data range: %s, %v", table, err)
	}
	if !bytes.Contains(table, []byte("<calculatedColumnFormula>Stock[[#This Row],[Units]]*2</calculatedColumnFormula>")) {
		t.Fatalf("calculated column metadata was not qualified: %s", table)
	}
}

func makeFillTemplate(t *testing.T, file string, blank bool) int {
	t.Helper()
	book := excelize.NewFile()
	defer book.Close()
	style, err := book.NewStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
	if err != nil {
		t.Fatal(err)
	}
	headers := []any{"SKU", "Units", "Total", "Notes"}
	if err := book.SetSheetRow("Sheet1", "B2", &headers); err != nil {
		t.Fatal(err)
	}
	for cell, value := range map[string]any{"F6": "Neighbor", "B8": "Footer"} {
		if err := book.SetCellValue("Sheet1", cell, value); err != nil {
			t.Fatal(err)
		}
	}
	if _, err := book.NewSheet("Rates sheet"); err != nil {
		t.Fatal(err)
	}
	if !blank {
		for cell, value := range map[string]any{"B3": "sample", "B4": "sample2", "C3": 4, "E3": "Sample note", "B5": "Totals"} {
			if err := book.SetCellValue("Sheet1", cell, value); err != nil {
				t.Fatal(err)
			}
		}
		for cell, value := range map[string]string{"D3": "C3*2", "D4": "C4*2", "D5": "SUM(D3:D4)+SUM('Rates sheet'!D3:D4)"} {
			if err := book.SetCellFormula("Sheet1", cell, value); err != nil {
				t.Fatal(err)
			}
		}
		if err := book.SetCellStyle("Sheet1", "C3", "D4", style); err != nil {
			t.Fatal(err)
		}
	}
	if err := book.AddTable("Sheet1", &excelize.Table{Name: "Stock", Range: "B2:E5"}); err != nil {
		t.Fatal(err)
	}
	tableRange, filterRange := "B2:E5", "B2:E4"
	totals := ` totalsRowCount="1" totalsRowShown="1"`
	formula := ""
	if blank {
		tableRange, filterRange, totals = "B2:E2", "B2:E2", ""
		formula = "<calculatedColumnFormula>[@Units]*2</calculatedColumnFormula>"
	}
	table := `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Stock" displayName="Stock" ref="` + tableRange + `"` + totals + `><autoFilter ref="` + filterRange + `"/><tableColumns count="4"><tableColumn id="1" name="SKU"/><tableColumn id="2" name="Units"/><tableColumn id="3" name="Total">` + formula + `</tableColumn><tableColumn id="4" name="Notes"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>`
	book.Pkg.Store("xl/tables/table1.xml", []byte(table))
	if err := book.SaveAs(file); err != nil {
		t.Fatal(err)
	}
	return style
}

func writeFillJob(t *testing.T, root string) string {
	t.Helper()
	spec := tableReportSpec{
		Version: 1, Kind: tableReportKind, Mode: "fill", Base: "master.xlsx", Inputs: "exports", Table: "Stock",
		Values: []reportMapping{{Source: "sku", Target: "SKU", Type: "text"}, {Source: "units", Target: "Units", Type: "integer"}},
	}
	payload, err := json.Marshal(spec)
	if err != nil {
		t.Fatal(err)
	}
	file := filepath.Join(root, "fill.json")
	writeReportFixture(t, file, payload)
	return file
}

package recipes

import (
	"bytes"
	"errors"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"

	"officeroutines/internal/data"
	"officeroutines/internal/officecli"
)

func TestOfficeCLISumRebindsTheRecordedColumn(t *testing.T) {
	if _, err := officecli.Resolve(); err != nil {
		t.Skipf("OfficeCLI unavailable: %v", err)
	}
	root := t.TempDir()
	library, err := Open(filepath.Join(root, "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	recipe, err := Decode(strings.NewReader(`{"version":1,"sum":{
		"source":{"table":"Stock","column":"Amount"},
		"destination":{"worksheet":"Summary","cell":"D2"}}}`))
	if err != nil {
		t.Fatal(err)
	}
	if err := library.Save("total", recipe); err != nil {
		t.Fatal(err)
	}
	files := []string{
		makeTarget(t, root, "north.xlsx", [][]any{{"SKU", "Amount", "Note", "Keep"}, {"A", 10, "", true}, {"B", 20, "", false}, {"C", -30, "", false}}),
		makeTarget(t, root, "south.xlsx", [][]any{{"SKU", "Note", "Amount", "Keep"}, {"A", "", 7, true}, {"B", "", 11, false}, {"C", "", 17, false}}),
	}
	for _, file := range files {
		book, err := excelize.OpenFile(file)
		if err != nil {
			t.Fatal(err)
		}
		if err := book.SetSheetName("Sheet1", "Data Set"); err != nil {
			t.Fatal(err)
		}
		if _, err := book.NewSheet("Summary"); err != nil {
			t.Fatal(err)
		}
		if err := book.Save(); err != nil {
			t.Fatal(err)
		}
		if err := book.Close(); err != nil {
			t.Fatal(err)
		}
	}
	before := readFixture(t, files[0])
	options := Options{Name: "total", Files: files, Output: filepath.Join(root, "results"), Preview: true}
	preview, err := library.Apply(t.Context(), options, nil)
	if err != nil || len(preview.Targets) != 2 || preview.OfficeCLICalls != 0 {
		t.Fatalf("preview failed: %+v, %v", preview, err)
	}
	if _, err := os.Stat(options.Output); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("preview created output: %v", err)
	}
	options.Preview = false
	receipt, err := library.Apply(t.Context(), options, nil)
	if err != nil || len(receipt.Targets) != 2 || receipt.OfficeCLICalls != 2 {
		t.Fatalf("replay failed: %+v, %v", receipt, err)
	}
	for i, want := range []struct {
		reference string
		value     float64
	}{{"B4:B6", 0}, {"C4:C6", 35}} {
		formula := "=SUM('Data Set'!" + want.reference + ")"
		plan, result := preview.Targets[i].Sum, receipt.Targets[i].Sum
		if plan == nil || plan.Value != nil || plan.Formula != formula || plan.Source.Range != want.reference ||
			result == nil || result.Formula != formula || result.Value == nil || *result.Value != want.value {
			t.Fatalf("SUM did not follow its current column: preview=%+v, replay=%+v", plan, result)
		}
	}
	if !bytes.Equal(readFixture(t, files[0]), before) {
		t.Fatal("copy replay changed the original")
	}
}

func TestSavedRecipeCalculatesThreeSumsWithAMovedNamedDestination(t *testing.T) {
	if _, err := officecli.Resolve(); err != nil {
		t.Skipf("OfficeCLI unavailable: %v", err)
	}
	root := t.TempDir()
	library, err := Open(filepath.Join(root, "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	recipe, err := Decode(strings.NewReader(`{"version":1,"table":"Stock","key":"SKU",
		"changes":[{"row":"A","column":"Amount","parameter":"new_amount"},{"row":"A","column":"Tax","value":10}],
		"sums":[{"source":{"table":"Stock","column":"Amount"},"destination":{"name":"WeeklySalesTotal"}},
		        {"source":{"table":"Stock","column":"Tax"},"destination":{"worksheet":"Owner's Summary","cell":"E2"}},
		        {"source":{"table":"Stock","column":"Rebate"},"destination":{"worksheet":"Owner's Summary","cell":"F2"}}]}`))
	if err != nil {
		t.Fatal(err)
	}
	if err := library.Save("weekly", recipe); err != nil {
		t.Fatal(err)
	}
	const summary = "Owner's Summary"
	const namedRef = "'Owner''s Summary'!$G$7"
	makeWorkbook := func(t *testing.T, name, reference string, merged bool) string {
		t.Helper()
		file := makeTarget(t, root, name, [][]any{
			{"SKU", "Tax", "Amount", "Rebate"}, {"B", 2, 11, 3}, {"A", 3, 7, 4}, {"C", 1, 17, 2},
		})
		book, err := excelize.OpenFile(file)
		if err != nil {
			t.Fatal(err)
		}
		defer book.Close()
		if _, err := book.NewSheet(summary); err != nil {
			t.Fatal(err)
		}
		if err := book.SetCellValue(summary, "D2", "Keep the old cell"); err != nil {
			t.Fatal(err)
		}
		if reference != "" {
			if err := book.SetDefinedName(&excelize.DefinedName{Name: "WeeklySalesTotal", RefersTo: reference}); err != nil {
				t.Fatal(err)
			}
		}
		if merged {
			if err := book.MergeCell(summary, "F2", "G2"); err != nil {
				t.Fatal(err)
			}
		}
		if err := book.Save(); err != nil {
			t.Fatal(err)
		}
		return file
	}
	file := makeWorkbook(t, "reordered.xlsx", namedRef, false)
	original := readFixture(t, file)
	options := Options{Name: "weekly", Files: []string{file}, Output: filepath.Join(root, "results"),
		Parameters: map[string]any{"new_amount": 40.5}, Preview: true}
	preview, err := library.Apply(t.Context(), options, nil)
	if err != nil || len(preview.Targets) != 1 || preview.OfficeCLICalls != 0 || preview.Targets[0].Cells != 5 ||
		len(preview.Targets[0].Sums) != 3 || preview.Targets[0].Sum != nil {
		t.Fatalf("preview did not resolve the edits and all three totals: %+v, %v", preview, err)
	}
	options.Preview = false
	receipt, err := library.Apply(t.Context(), options, nil)
	if err != nil || len(receipt.Targets) != 1 || len(receipt.Targets[0].Sums) != 3 || receipt.OfficeCLICalls != 2 {
		t.Fatalf("expected one table update batch and one formula batch: %+v, %v", receipt, err)
	}
	for i, expected := range []struct {
		cell, ref, name string
		value           float64
	}{{"G7", "C4:C6", "WeeklySalesTotal", 68.5}, {"E2", "B4:B6", "", 13}, {"F2", "D4:D6", "", 9}} {
		planned, wrote := preview.Targets[0].Sums[i], receipt.Targets[0].Sums[i]
		formula := "=SUM('Sheet1'!" + expected.ref + ")"
		if planned.Destination.Cell != expected.cell || planned.DestinationName != expected.name || planned.Formula != formula || planned.Value != nil ||
			wrote.DestinationName != expected.name ||
			wrote.Destination != planned.Destination || wrote.Formula != formula || wrote.Value == nil || *wrote.Value != expected.value {
			t.Fatalf("the SUM did not use the resolved range and updated values: %+v, %+v", planned, wrote)
		}
	}
	checkTarget(t, receipt.Targets[0].Output, map[string]string{"C4": "11", "C5": "40.5", "C6": "17", "B5": "10", "D5": "4"})
	book, err := excelize.OpenFile(receipt.Targets[0].Output)
	if err != nil {
		t.Fatal(err)
	}
	defer book.Close()
	if value, err := book.GetCellValue(summary, "D2"); err != nil || value != "Keep the old cell" {
		t.Fatalf("replaying a moved name changed its former destination: %q, %v", value, err)
	}
	if !bytes.Equal(original, readFixture(t, file)) {
		t.Fatal("copy replay changed the input workbook")
	}

	t.Setenv("OFRT_OFFICECLI", filepath.Join(root, "unavailable"))
	for _, invalid := range []struct {
		name, reference, message string
		merged                   bool
	}{
		{"merged", namedRef, "destination F2 is inside a merged region", true},
		{"missing", "", "workbook name \"WeeklySalesTotal\" is missing", false},
		{"multiple-cells", namedRef + ":$H$7", "must refer to one absolute cell", false},
	} {
		t.Run(invalid.name, func(t *testing.T) {
			invalidFile := makeWorkbook(t, invalid.name+".xlsx", invalid.reference, invalid.merged)
			options.Files = []string{file, invalidFile}
			options.Output = filepath.Join(root, "failed-"+invalid.name)
			if _, err := library.Apply(t.Context(), options, nil); err == nil || !strings.Contains(err.Error(), invalid.message) {
				t.Fatalf("the invalid destination should stop the batch before invoking OfficeCLI: %v", err)
			}
			if _, err := os.Stat(options.Output); !errors.Is(err, os.ErrNotExist) {
				t.Fatalf("failed preflight created the output directory: %v", err)
			}
		})
	}
	recipe.Sums[1].Destination = data.ExcelCellRef{Worksheet: summary, Cell: "G7"}
	if err := library.Save("overlap", recipe); err != nil {
		t.Fatal(err)
	}
	options.Name, options.Files, options.Preview = "overlap", []string{file}, true
	if _, err := library.Apply(t.Context(), options, nil); err == nil || !strings.Contains(err.Error(), "more than one SUM") {
		t.Fatalf("a name and address resolving to the same cell were accepted: %v", err)
	}
}

func TestSumRecipeRejectsRepeatedAndDependentDestinations(t *testing.T) {
	first := data.ExcelSum{Source: data.ExcelSelection{Worksheet: "Data", Range: "C1:C9"},
		Destination: data.ExcelCellRef{Worksheet: "Summary", Cell: "D2"}}
	second := data.ExcelSum{Source: first.Source, Destination: data.ExcelCellRef{Worksheet: "summary", Cell: "$d$2"}}
	recipe := Recipe{Version: 1, Sums: []data.ExcelSum{first, second}}
	if err := recipe.Validate(); err == nil || !strings.Contains(err.Error(), "more than one SUM") {
		t.Fatalf("the recipe accepted overlapping destinations: %v", err)
	}
	second.Destination.Cell = "E2"
	second.Source = data.ExcelSelection{Worksheet: "Summary", Range: "D:D"}
	recipe.Sums[1] = second
	if err := recipe.Validate(); err == nil || !strings.Contains(err.Error(), "inside another SUM's source range") {
		t.Fatalf("the recipe accepted dependent SUM outputs: %v", err)
	}
}

func TestSavedSumAndEditsUseTheSuppliedTypedRowKey(t *testing.T) {
	root := t.TempDir()
	library, err := Open(filepath.Join(root, "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	recipe, err := Decode(strings.NewReader(`{"version":1,"table":"Stock","key":"SKU",
		"changes":[{"row":"007","column":"Jan","value":19}],
		"row_parameters":[{"name":"sku","table":"Stock","key_column":"SKU","key":"007"}],
		"sum":{"row_source":{"table":"Stock","key_column":"SKU","key":"007","columns":["Jan","Feb","Mar"]},
		"destination":{"name":"QuarterTotal"}}}`))
	if err != nil {
		t.Fatal(err)
	}
	if err := library.Save("quarter", recipe); err != nil {
		t.Fatal(err)
	}
	makeWorkbook := func(t *testing.T, name string, firstKey, secondKey any) string {
		t.Helper()
		file := makeTarget(t, root, name, [][]any{
			{"SKU", "Mar", "Jan", "Feb"}, {firstKey, 900, 100, 200}, {secondKey, 14, 9, 21}, {"007", 700, 800, 500},
		})
		book, err := excelize.OpenFile(file)
		if err != nil {
			t.Fatal(err)
		}
		defer book.Close()
		if _, err := book.NewSheet("Summary"); err != nil {
			t.Fatal(err)
		}
		if err := book.SetDefinedName(&excelize.DefinedName{Name: "QuarterTotal", RefersTo: "Summary!$I$4"}); err != nil {
			t.Fatal(err)
		}
		if err := book.Save(); err != nil {
			t.Fatal(err)
		}
		return file
	}
	file := makeWorkbook(t, "reordered.xlsx", 19, "019")
	const formula = "=SUM('Sheet1'!C5,'Sheet1'!D5,'Sheet1'!B5)"
	options := Options{Name: "quarter", Files: []string{file}, Output: filepath.Join(root, "results"), Preview: true,
		Parameters: map[string]any{"sku": "019"}}
	preview, err := library.Apply(t.Context(), options, nil)
	if err != nil || len(preview.Targets) != 1 || preview.OfficeCLICalls != 0 {
		t.Fatalf("keyed SUM preview failed: %+v, %v", preview, err)
	}
	planned := preview.Targets[0].Sum
	if planned == nil || planned.Source.Worksheet != "Sheet1" || planned.Source.Range != "" ||
		!slices.Equal(planned.SourceCells, []string{"C5", "D5", "B5"}) || planned.Formula != formula || planned.Value != nil {
		t.Fatalf("unexpected resolved SUM: %+v", planned)
	}
	edits := preview.Targets[0].EditPreview
	if edits == nil || len(edits.Edits) != 1 || edits.Edits[0].Cell != "C5" || edits.Edits[0].Key["SKU"] != "019" ||
		edits.Edits[0].Before != 9.0 || edits.Edits[0].After != 19.0 {
		t.Fatalf("preview did not include the parameterized row edit alongside the SUM: %+v", edits)
	}
	checkTarget(t, file, map[string]string{"C5": "9"})
	options.Preview = false
	t.Run("OfficeCLI", func(t *testing.T) {
		if _, err := officecli.Resolve(); err != nil {
			t.Skipf("OfficeCLI unavailable: %v", err)
		}
		options := options
		if !data.ValidPreviewID(preview.PreviewID) {
			t.Fatal("preview did not issue an ID")
		}
		options.PreviewID = preview.PreviewID
		receipt, err := library.Apply(t.Context(), options, nil)
		if err != nil || len(receipt.Targets) != 1 || receipt.OfficeCLICalls != 2 || receipt.PreviewID != preview.PreviewID {
			t.Fatalf("keyed SUM failed: %+v, %v", receipt, err)
		}
		got := receipt.Targets[0].Sum
		if got == nil || got.Value == nil || *got.Value != 54 || got.Formula != formula || !slices.Equal(got.SourceCells, planned.SourceCells) {
			t.Fatalf("SUM did not read the updated keyed row: %+v", got)
		}
		checkTarget(t, receipt.Targets[0].Output, map[string]string{"C4": "100", "C5": "19", "C6": "800"})
		checkTarget(t, file, map[string]string{"C5": "9"})
	})
	t.Setenv("OFRT_OFFICECLI", filepath.Join(root, "unavailable"))
	for _, invalid := range []struct{ name, key, message string }{
		{"missing", "other-key", "missing the recorded row key"},
		{"duplicate", "019", "duplicate row key"},
	} {
		t.Run(invalid.name, func(t *testing.T) {
			invalidFile := makeWorkbook(t, invalid.name+".xlsx", invalid.key, invalid.key)
			options.Files = []string{file, invalidFile}
			options.Output = filepath.Join(root, "failed-"+invalid.name)
			if _, err := library.Apply(t.Context(), options, nil); err == nil || !strings.Contains(err.Error(), invalid.message) {
				t.Fatalf("invalid SUM key did not stop replay before OfficeCLI: %v", err)
			}
			if _, err := os.Stat(options.Output); !errors.Is(err, os.ErrNotExist) {
				t.Fatalf("failed preflight created an output directory: %v", err)
			}
		})
	}
}

func TestSavedSumSupportsRowsAndRejectsUnsafeDestinations(t *testing.T) {
	root := t.TempDir()
	library, err := Open(filepath.Join(root, "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	book := excelize.NewFile()
	defer book.Close()
	if err := book.SetSheetRow("Sheet1", "A7", &[]any{12, 13}); err != nil {
		t.Fatal(err)
	}
	if err := book.MergeCell("Sheet1", "C8", "D8"); err != nil {
		t.Fatal(err)
	}
	file := filepath.Join(root, "rows.xlsx")
	if err := book.SaveAs(file); err != nil {
		t.Fatal(err)
	}
	sum := data.ExcelSum{Source: data.ExcelSelection{Worksheet: "Sheet1", Range: "7:7"},
		Destination: data.ExcelCellRef{Worksheet: "Sheet1", Cell: "C7"}}
	recipe := Recipe{Version: 1, Sum: &sum}
	if err := recipe.Validate(); err == nil || !strings.Contains(err.Error(), "inside its source") {
		t.Fatalf("circular SUM accepted: %v", err)
	}
	sum.Destination.Cell = "D8"
	if err := library.Save("merged-total", recipe); err != nil {
		t.Fatal(err)
	}
	options := Options{Name: "merged-total", Files: []string{file}, Preview: true}
	if _, err := library.Apply(t.Context(), options, nil); err == nil || !strings.Contains(err.Error(), "merged region") {
		t.Fatalf("a SUM targeting a merge was accepted: %v", err)
	}
	sum.Destination.Cell = "E8"
	if err := library.Save("row-total", recipe); err != nil {
		t.Fatal(err)
	}
	if _, err := officecli.Resolve(); err != nil {
		t.Skipf("OfficeCLI unavailable: %v", err)
	}
	options.Name, options.Preview, options.Output = "row-total", false, filepath.Join(root, "row-results")
	receipt, err := library.Apply(t.Context(), options, nil)
	if err != nil || len(receipt.Targets) != 1 || receipt.Targets[0].Sum == nil ||
		receipt.Targets[0].Sum.Value == nil || *receipt.Targets[0].Sum.Value != 25 {
		t.Fatalf("whole-row SUM was not saved: %+v, %v", receipt, err)
	}
}

func TestSumRollsBackLibraryWithoutDroppingTheOperation(t *testing.T) {
	root := t.TempDir()
	library, err := Open(filepath.Join(root, "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	sum := &data.ExcelSum{Source: data.ExcelSelection{Worksheet: "Sheet1", Range: "$B$2:$B$9"},
		Destination: data.ExcelCellRef{Worksheet: "Sheet1", Cell: "$C$1"}}
	if err := library.Save("weekly-total", Recipe{Version: 1, Sum: sum}); err != nil {
		t.Fatal(err)
	}
	export, err := library.ExportRollback(filepath.Join(root, "previous"))
	if err != nil || !slices.Equal(export.SkippedSum, []string{"weekly-total"}) || export.Recipes != 0 {
		t.Fatalf("rollback export reported a SUM recipe as compatible: %+v, %v", export, err)
	}
	after, err := library.Load("weekly-total")
	if err != nil || after.Sum == nil || *after.Sum != *sum {
		t.Fatalf("active recipe changed during rollback export: %+v, %v", after, err)
	}
}

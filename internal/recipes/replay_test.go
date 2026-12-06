package recipes

import (
	"bytes"
	"errors"
	"os"
	"path/filepath"
	"reflect"
	"runtime"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
	"officeroutines/internal/data"
	"officeroutines/internal/officecli"
)

const recordedFixture = `{"version":1,"table":"Stock","key":"SKU","changes":[
	{"row":"007","column":"Note","value":"=follow up"},
	{"row":7,"column":"Note","value":null},
	{"row":7,"column":"Approved","value":true},
	{"row":"007","column":"Quantity","parameter":"count"}]}`

func TestOfficeCLIRecipeReplaysSparseCellEdits(t *testing.T) {
	if _, err := officecli.Resolve(); err != nil {
		t.Skipf("OfficeCLI unavailable: %v", err)
	}
	root := t.TempDir()
	library, err := Open(filepath.Join(root, "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	recipe, err := Decode(strings.NewReader(recordedFixture))
	if err != nil {
		t.Fatal(err)
	}
	if err := library.Save("weekly", recipe); err != nil {
		t.Fatal(err)
	}
	original := makeTarget(t, root, "a.xlsx", [][]any{
		{"SKU", "Quantity", "Note", "Approved"}, {"007", 5, "Check", false}, {7, 8, "Old", false}, {"Keep", 9, "Keep", true},
	})
	reordered := makeTarget(t, root, "b.xlsx", [][]any{
		{"Approved", "Note", "SKU", "Quantity"}, {false, "Old", 7, 8}, {true, "Keep", "Keep", 9}, {false, "Check", "007", 5},
	})
	before := readFixture(t, original)
	options := Options{Name: "weekly", Files: []string{original, reordered}, Output: filepath.Join(root, "results"),
		Parameters: map[string]any{"count": 12.5}, Preview: true}
	preview, err := library.Apply(t.Context(), options, nil)
	if err != nil || len(preview.Targets) != 2 || preview.Targets[1].Cells != 4 || preview.OfficeCLICalls != 0 {
		t.Fatalf("preview did not match both workbook shapes: %+v, %v", preview, err)
	}
	want := &data.ExcelEditPreview{Table: "Stock", Worksheet: "Sheet1", Edits: []data.ExcelCellEdit{
		{Cell: "B4", Column: "Note", Key: map[string]any{"SKU": 7.0}, Before: "Old", After: nil},
		{Cell: "A4", Column: "Approved", Key: map[string]any{"SKU": 7.0}, Before: false, After: true},
		{Cell: "B6", Column: "Note", Key: map[string]any{"SKU": "007"}, Before: "Check", After: "=follow up"},
		{Cell: "D6", Column: "Quantity", Key: map[string]any{"SKU": "007"}, Before: 5.0, After: 12.5},
	}}
	if !reflect.DeepEqual(preview.Targets[1].EditPreview, want) {
		t.Fatalf("preview did not report the resolved cells and typed values: %+v", preview.Targets[1].EditPreview)
	}
	if _, err := os.Stat(options.Output); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("preview published files: %v", err)
	}
	options.Preview = false
	result, err := library.Apply(t.Context(), options, nil)
	if err != nil || len(result.Targets) != 2 || result.OfficeCLICalls != 2 {
		t.Fatalf("saved replay failed: %+v, %v", result, err)
	}
	if result.Targets[1].EditPreview != nil {
		t.Fatal("the write receipt included preview values")
	}
	checkTarget(t, result.Targets[0].Output, map[string]string{"B4": "12.5", "C4": "=follow up", "C5": "", "D5": "1", "B5": "8", "C6": "Keep"})
	checkTarget(t, result.Targets[1].Output, map[string]string{"D6": "12.5", "B6": "=follow up", "B4": "", "A4": "1", "A6": "0", "B5": "Keep"})
	if !bytes.Equal(before, readFixture(t, original)) {
		t.Fatal("copy replay modified the original workbook")
	}
	options.Files, options.Output = []string{result.Targets[1].Output}, filepath.Join(root, "repeat-results")
	repeated, err := library.Apply(t.Context(), options, nil)
	if err != nil {
		t.Fatal(err)
	}
	checkTarget(t, repeated.Targets[0].Output, map[string]string{"D6": "12.5", "B6": "=follow up", "B4": "", "A4": "1", "B5": "Keep"})
	duplicate := makeTarget(t, root, "duplicate.xlsx", [][]any{
		{"SKU", "Quantity", "Note", "Approved"}, {"007", 1, "Old", false}, {"007", 2, "Old", false}, {7, 8, "Old", false},
	})
	options.Files = []string{original, duplicate}
	options.Output = filepath.Join(root, "failed-results")
	if _, err := library.Apply(t.Context(), options, nil); err == nil || !strings.Contains(err.Error(), "duplicate recipe key") {
		t.Fatalf("replay accepted ambiguous keys: %v", err)
	}
	if _, err := os.Stat(options.Output); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("failed replay published a partial batch: %v", err)
	}
	missing := makeTarget(t, root, "missing.xlsx", [][]any{
		{"SKU", "Quantity", "Note", "Approved"}, {"007", 1, "Old", false}, {"Other", 2, "Old", false}, {"Missing", 8, "Old", false},
	})
	previewOptions := Options{Name: "weekly", Files: []string{missing}, Preview: true, Parameters: options.Parameters}
	if _, err := library.Apply(t.Context(), previewOptions, nil); err == nil || !strings.Contains(err.Error(), "missing 1 recipe keys") {
		t.Fatalf("preview accepted a missing key: %v", err)
	}
	options.Files, options.Output, options.InPlace = []string{original}, "", true
	if _, err := library.Apply(t.Context(), options, nil); err != nil {
		t.Fatal(err)
	}
	checkTarget(t, original, map[string]string{"B4": "12.5", "C4": "=follow up", "C5": "", "D5": "1", "C6": "Keep"})
}

func TestSavedPreviewRejectsChangedInputsAndAnyChangedWorkbook(t *testing.T) {
	root := t.TempDir()
	library, err := Open(filepath.Join(root, "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	recipe, err := Decode(strings.NewReader(recordedFixture))
	if err != nil {
		t.Fatal(err)
	}
	if err := library.Save("weekly", recipe); err != nil {
		t.Fatal(err)
	}
	rows := [][]any{{"SKU", "Quantity", "Note", "Approved"}, {"007", 5, "Check", false}, {7, 8, "Old", false}, {"Keep", 9, "Keep", true}}
	files := []string{makeTarget(t, root, "first.xlsx", rows), makeTarget(t, root, "second.xlsx", rows)}
	options := Options{Name: "weekly", Files: files, Parameters: map[string]any{"count": 12.5}, Preview: true}
	preview, err := library.Apply(t.Context(), options, nil)
	if err != nil || !data.ValidPreviewID(preview.PreviewID) || preview.OfficeCLICalls != 0 {
		t.Fatalf("missing checked preview: %+v, %v", preview, err)
	}
	options.Preview, options.PreviewID, options.Output = false, preview.PreviewID, filepath.Join(root, "refused")
	t.Setenv("OFRT_OFFICECLI", filepath.Join(root, "unavailable"))
	reject := func(reason string) {
		t.Helper()
		if _, err := library.Apply(t.Context(), options, nil); !errors.Is(err, errStalePreview) {
			t.Fatalf("%s should invalidate the preview before OfficeCLI: %v", reason, err)
		}
		if _, err := os.Stat(options.Output); !errors.Is(err, os.ErrNotExist) {
			t.Fatalf("%s published output: %v", reason, err)
		}
	}
	options.Parameters["count"] = 13.5
	reject("changed inputs")
	options.Parameters["count"] = 12.5
	options.Files = files[:1]
	reject("changed target list")
	options.Files = files
	replaceRecipe := func(replacement Recipe) {
		t.Helper()
		if err := library.Delete("weekly"); err != nil {
			t.Fatal(err)
		}
		if err := library.Save("weekly", replacement); err != nil {
			t.Fatal(err)
		}
	}
	recipe.Description = "Changed after preview"
	replaceRecipe(recipe)
	reject("changed recipe")
	recipe.Description = ""
	replaceRecipe(recipe)
	book, err := excelize.OpenFile(files[1])
	if err != nil {
		t.Fatal(err)
	}
	defer book.Close()
	if err := book.SetCellValue("Sheet1", "B4", 9); err != nil {
		t.Fatal(err)
	}
	if err := book.Save(); err != nil {
		t.Fatal(err)
	}
	reject("changed second workbook")
	checkTarget(t, files[0], map[string]string{"B4": "5"})
	checkTarget(t, files[1], map[string]string{"B4": "9"})
}

func TestSavedEditPreviewsShareAReceiptBudget(t *testing.T) {
	root := t.TempDir()
	library, err := Open(filepath.Join(root, "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	recipe, err := Decode(strings.NewReader(`{"version":1,"table":"Stock","key":"SKU",
		"changes":[{"row":"019","column":"Note","value":"Done"}]}`))
	if err != nil {
		t.Fatal(err)
	}
	if err := library.Save("note", recipe); err != nil {
		t.Fatal(err)
	}
	longText := strings.Repeat("<", 32767)
	rows := [][]any{{"SKU", "Note", "Jan", "Feb"}, {"019", longText, 9, 21}, {19, "Other", 10, 12}, {"007", "Keep", 1, 2}}
	files := []string{makeTarget(t, root, "first.xlsx", rows), makeTarget(t, root, "second.xlsx", rows)}
	result, err := library.Apply(t.Context(), Options{Name: "note", Files: files, Preview: true}, nil)
	if err != nil || len(result.Targets) != 2 || result.OfficeCLICalls != 0 {
		t.Fatalf("preview failed: %+v, %v", result, err)
	}
	first, second := result.Targets[0].EditPreview, result.Targets[1].EditPreview
	if first == nil || len(first.Edits) != 1 || first.Edits[0].Before != longText || first.Omitted != 0 ||
		second == nil || len(second.Edits) != 0 || second.Omitted != 1 || result.Targets[1].Cells != 1 {
		t.Fatal("preview lost an exact value or failed to account for an omitted edit")
	}
}

func TestInPlaceReplayPreservesASourceChangedDuringReadback(t *testing.T) {
	if runtime.GOOS != "darwin" && runtime.GOOS != "linux" {
		t.Skip("the fixture uses a POSIX OfficeCLI wrapper")
	}
	actual, err := officecli.Resolve()
	if err != nil {
		t.Skipf("OfficeCLI unavailable: %v", err)
	}
	root := t.TempDir()
	workbook := makeTarget(t, root, "target.xlsx", [][]any{
		{"SKU", "Quantity", "Note", "Approved"}, {"007", 5, "Check", false}, {7, 8, "Old", false}, {"Other", 10, "Keep", true},
	})
	before := readFixture(t, workbook)
	library, err := Open(filepath.Join(root, "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	recipe, err := Decode(strings.NewReader(recordedFixture))
	if err != nil {
		t.Fatal(err)
	}
	if err := library.Save("weekly", recipe); err != nil {
		t.Fatal(err)
	}
	shim := filepath.Join(root, "officecli-shim")
	if err := os.WriteFile(shim, []byte(`#!/bin/sh
set -eu
"$RECIPE_REAL_OFFICECLI" "$@"
printf 'saved elsewhere' >> "$RECIPE_CHANGED_TARGET"
`), 0o700); err != nil {
		t.Fatal(err)
	}
	t.Setenv("OFRT_OFFICECLI", shim)
	t.Setenv("RECIPE_REAL_OFFICECLI", actual)
	t.Setenv("RECIPE_CHANGED_TARGET", workbook)
	options := Options{Name: "weekly", Files: []string{workbook}, InPlace: true, Parameters: map[string]any{"count": 12.5}}
	if _, err := library.Apply(t.Context(), options, nil); err == nil || !strings.Contains(err.Error(), "source workbook changed") {
		t.Fatalf("in-place replay accepted the changed source: %v", err)
	}
	if !bytes.Equal(readFixture(t, workbook), append(before, []byte("saved elsewhere")...)) {
		t.Fatal("the verified replacement overwrote changes from another process")
	}
}

func makeTarget(t *testing.T, root, name string, rows [][]any) string {
	t.Helper()
	book := excelize.NewFile()
	defer book.Close()
	for index, fields := range rows {
		address, err := excelize.CoordinatesToCellName(1, index+3)
		if err != nil {
			t.Fatal(err)
		}
		if err := book.SetSheetRow("Sheet1", address, &fields); err != nil {
			t.Fatal(err)
		}
	}
	if err := book.AddTable("Sheet1", &excelize.Table{Name: "Stock", Range: "A3:D6"}); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(root, name)
	if err := book.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	return path
}

func checkTarget(t *testing.T, path string, expected map[string]string) {
	t.Helper()
	book, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer book.Close()
	for address, want := range expected {
		actual, err := book.GetCellValue("Sheet1", address, excelize.Options{RawCellValue: true})
		if err != nil || actual != want {
			t.Fatalf("%s: %s = %q, wanted %q (%v)", filepath.Base(path), address, actual, want, err)
		}
		if formula, err := book.GetCellFormula("Sheet1", address); err != nil || formula != "" {
			t.Fatalf("%s: unexpected formula at %s: %q (%v)", filepath.Base(path), address, formula, err)
		}
	}
}

func readFixture(t *testing.T, path string) []byte {
	t.Helper()
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	return data
}

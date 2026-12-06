package recipes

import (
	"os"
	"path/filepath"
	"strings"
	"testing"

	"officeroutines/internal/data"
)

func TestRollbackExportKeepsTheActiveLibraryAndExistingDestination(t *testing.T) {
	root := t.TempDir()
	library, err := Open(filepath.Join(root, "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	recipe, err := Decode(strings.NewReader(recordedFixture))
	if err != nil {
		t.Fatal(err)
	}
	recipe.Description = "Review the weekly stock report."
	if err := library.Save("weekly", recipe); err != nil {
		t.Fatal(err)
	}
	live := recipe
	live.FinalSelection = &data.ExcelSelection{Worksheet: "Stock", Range: "B:B"}
	if err := library.Save("review-stock", live); err != nil {
		t.Fatal(err)
	}
	destination := filepath.Join(root, "rollback")
	result, err := library.ExportRollback(destination)
	if err != nil || result.Recipes != 1 || result.Directory != destination ||
		len(result.SkippedLiveExcel) != 1 || result.SkippedLiveExcel[0] != "review-stock" {
		t.Fatalf("rollback export: %+v, %v", result, err)
	}
	exported, err := Open(destination)
	if err != nil {
		t.Fatal(err)
	}
	copied, err := exported.Load("weekly")
	if err != nil || copied.Description != "" || copied.Table != recipe.Table || len(copied.Changes) != len(recipe.Changes) {
		t.Fatalf("rollback recipe: %+v, %v", copied, err)
	}
	if _, err := exported.Load("review-stock"); !os.IsNotExist(err) {
		t.Fatalf("rollback export copied a recipe with a required live selection: %v", err)
	}
	active, err := library.Load("weekly")
	if err != nil || active.Description != recipe.Description {
		t.Fatalf("active recipe: %+v, %v", active, err)
	}
	marker := filepath.Join(destination, "keep.txt")
	if err := os.WriteFile(marker, []byte("existing results"), 0o600); err != nil {
		t.Fatal(err)
	}
	if _, err := library.ExportRollback(destination); err == nil {
		t.Fatal("rollback export replaced an existing directory")
	}
	content, err := os.ReadFile(marker)
	if err != nil || string(content) != "existing results" {
		t.Fatalf("existing results were lost: %v", err)
	}
}

package pipeline

import (
	"encoding/json"
	"os"
	"path/filepath"
	"testing"

	"officeroutines/internal/data"
)

func TestDeduplicationRetainsSourceCoordinatesAcrossCachedRuns(t *testing.T) {
	root := t.TempDir()
	makeCatalog(t, filepath.Join(root, "catalog.xlsx"))
	if err := os.Mkdir(filepath.Join(root, "exports"), 0o700); err != nil {
		t.Fatal(err)
	}
	write(t, filepath.Join(root, "exports", "branch.csv"), "Code,Name\n0010,Old Widget\n0020,Branch only\n")
	var spec Spec
	if err := json.Unmarshal([]byte(`{
		"sources":[{"name":"combined","columns":[{"name":"sku","type":"text"},{"name":"description","type":"text"}],
			"provenance":{"file":"source_file","sheet":"source_sheet","table":"source_table","row":"source_row"},
			"files":[{"path":"exports","glob":"*.csv","columns":{"sku":"Code","description":"Name"}},
				{"path":"catalog.xlsx","table":"catalog","columns":{"sku":"SKU","description":"Description"}}]}],
		"steps":[{"name":"latest","op":"deduplicate","input":"combined","keys":["sku"],"keep":"last"}],
		"outputs":[{"table":"latest","file":"latest.csv"}]
	}`), &spec); err != nil {
		t.Fatal(err)
	}
	cache := data.NewCache(data.DefaultCacheBytes)
	for round := range 2 {
		stage := t.TempDir()
		reader := &data.Reader{Cache: cache}
		if _, err := Run(t.Context(), reader, spec, root, stage); err != nil {
			t.Fatal(err)
		}
		if round == 1 && reader.Stats.CacheHits != 2 {
			t.Fatalf("expected cached rows on the repeat job: %+v", reader.Stats)
		}
		checkCSV(t, filepath.Join(stage, "latest.csv"), [][]string{
			{"sku", "description", "source_file", "source_sheet", "source_table", "source_row"},
			{"0020", "Branch only", "exports/branch.csv", "", "", "3"},
			{"0010", "Widget", "catalog.xlsx", "Sheet1", "Catalog", "4"},
			{"B-05", "Bolts", "catalog.xlsx", "Sheet1", "Catalog", "5"},
			{"Z-99", "Unused", "catalog.xlsx", "Sheet1", "Catalog", "6"},
		})
	}
}

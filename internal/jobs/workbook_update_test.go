package jobs

import (
	"bytes"
	"errors"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

func TestSavedWorkbookUpdateRejectsAmbiguityBeforeWriting(t *testing.T) {
	for _, scenario := range []struct {
		name    string
		keys    []string
		input   string
		formula bool
		wanted  string
	}{
		{"missing key", []string{"0010", "B-05"}, "Z-99,12\n", false, "missing 1 update keys"},
		{"duplicate target", []string{"0010", "0010"}, "0010,12\n", false, "more than one row for an update key"},
		{"duplicate source", []string{"0010", "B-05"}, "0010,12\n0010,13\n", false, "empty or duplicate key"},
		{"formula target", []string{"0010", "B-05"}, "0010,12\n", true, "would replace the formula at C4"},
	} {
		t.Run(scenario.name, func(t *testing.T) {
			root := t.TempDir()
			t.Setenv("OFFICERELAY_OFFICECLI", filepath.Join(root, "unused-officecli"))
			template := filepath.Join(root, "template.xlsx")
			book := excelize.NewFile()
			defer book.Close()
			rows := [][]any{{"SKU", "Stock"}, {scenario.keys[0], 10}, {scenario.keys[1], 5}}
			for i, row := range rows {
				address, err := excelize.CoordinatesToCellName(2, i+3)
				if err != nil {
					t.Fatal(err)
				}
				if err := book.SetSheetRow("Sheet1", address, &row); err != nil {
					t.Fatal(err)
				}
			}
			if scenario.formula {
				if err := book.SetCellFormula("Sheet1", "C4", "1+2"); err != nil {
					t.Fatal(err)
				}
			}
			if err := book.AddTable("Sheet1", &excelize.Table{Name: "StockReport", Range: "B3:C5"}); err != nil {
				t.Fatal(err)
			}
			if err := book.SaveAs(template); err != nil {
				t.Fatal(err)
			}
			original, err := os.ReadFile(template)
			if err != nil {
				t.Fatal(err)
			}
			job := filepath.Join(root, "job.json")
			for path, payload := range map[string]string{filepath.Join(root, "data.csv"): "sku,stock\n" + scenario.input, job: `{
				"version":1,"kind":"pipeline",
				"sources":[{"name":"data","columns":[{"name":"sku","type":"text"},{"name":"stock","type":"integer"}],"files":[{"path":"data.csv"}]}],
				"outputs":[{"table":"data","file":"copy.xlsx","update":{"path":"template.xlsx","table":"StockReport","keys":["sku"],"columns":{"sku":"SKU","stock":"Stock"}}}]
			}`} {
				if err := os.WriteFile(path, []byte(payload), 0o600); err != nil {
					t.Fatal(err)
				}
			}
			output := filepath.Join(root, "results")
			if _, err := Run(t.Context(), Options{JobPath: job, OutputPath: output}, nil, ""); err == nil || !strings.Contains(err.Error(), scenario.wanted) {
				t.Fatalf("wanted %q, got %v", scenario.wanted, err)
			}
			if _, err := os.Stat(output); !errors.Is(err, os.ErrNotExist) {
				t.Fatalf("failed workbook update left an output: %v", err)
			}
			current, err := os.ReadFile(template)
			if err != nil || !bytes.Equal(original, current) {
				t.Fatalf("failed workbook update modified its template: %v", err)
			}
		})
	}
}

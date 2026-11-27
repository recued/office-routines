package pipeline

import (
	"context"
	"encoding/csv"
	"encoding/json"
	"fmt"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"
	"time"

	"github.com/xuri/excelize/v2"

	"officeroutines/internal/data"
	"officeroutines/internal/ooxml"
)

func TestPipelineCombinesFilesAndSpillsWithTheSameResults(t *testing.T) {
	input := t.TempDir()
	makeCatalog(t, filepath.Join(input, "catalog.xlsx"))
	if err := os.Mkdir(filepath.Join(input, "north"), 0o700); err != nil {
		t.Fatal(err)
	}
	write(t, filepath.Join(input, "north", "a.csv"), "Event,SKU,Branch,Units,Amount\nE1,0010,North,2,0.10\nD1,B-05,North,1,9.99\n")
	write(t, filepath.Join(input, "north", "b.csv"), "Event,SKU,Branch,Units,Amount\nE2,0010,North,1,2e-1\nE3,M-00,North,1,5.00\n")
	write(t, filepath.Join(input, "south.csv"), "Side,Total,Entry,Product,Qty\nSouth,1.01,D1,B-05,2\nSouth,75.00,E4,B-05,0\nSouth,1.20,E5,B-05,1\n")
	var spec Spec
	if err := json.Unmarshal([]byte(`{
		"sources": [
			{"name":"catalog","columns":[{"name":"sku","type":"text"},{"name":"description","type":"text"},{"name":"listed","type":"date"}],
			 "files":[{"path":"catalog.xlsx","table":"Catalog","columns":{"sku":"SKU","description":"Description","listed":"Listed"}}]},
			{"name":"north","columns":[{"name":"event","type":"text"},{"name":"sku","type":"text"},{"name":"branch","type":"text"},{"name":"units","type":"integer"},{"name":"amount","type":"decimal","scale":2}],
			 "files":[{"path":"north","glob":"*.csv","columns":{"event":"Event","sku":"SKU","branch":"Branch","units":"Units","amount":"Amount"}}]},
			{"name":"north_again","columns":[{"name":"event","type":"text"},{"name":"sku","type":"text"},{"name":"branch","type":"text"},{"name":"units","type":"integer"},{"name":"amount","type":"decimal","scale":2}],
			 "files":[{"path":"north","glob":"*.csv","columns":{"event":"Event","sku":"SKU","branch":"Branch","units":"Units","amount":"Amount"}}]},
			{"name":"south","columns":[{"name":"event","type":"text"},{"name":"sku","type":"text"},{"name":"branch","type":"text"},{"name":"units","type":"integer"},{"name":"amount","type":"decimal","scale":2}],
			 "files":[{"path":"south.csv","columns":{"event":"Entry","sku":"Product","branch":"Side","units":"Qty","amount":"Total"}}]}
		],
		"steps": [
			{"name":"all","op":"append","inputs":["north_again","south"]},
			{"name":"deduped","op":"deduplicate","input":"all","keys":["event"],"keep":"last"},
			{"name":"positive","op":"filter","input":"deduped","where":[{"column":"units","test":"gt","value":"0"}]},
			{"name":"joined","op":"join","left":"positive","right":"catalog","join_kind":"full",
			 "keys":[{"left":"sku","right":"sku"}]},
			{"name":"unknown","op":"join","left":"positive","right":"catalog","join_kind":"left_only",
			 "keys":[{"left":"sku","right":"sku"}]},
			{"name":"unsold","op":"join","left":"positive","right":"catalog","join_kind":"right_only",
			 "keys":[{"left":"sku","right":"sku"}]},
			{"name":"totals","op":"group","input":"positive","by":["branch"],"totals":[
			 {"name":"entries","op":"count"},{"name":"total","op":"sum","column":"amount"}]}
		],
		"outputs": [
			{"table":"joined","file":"joined.xlsx"},
			{"table":"unknown","file":"unknown.csv"},
			{"table":"unsold","file":"unsold.csv"},
			{"table":"totals","file":"totals.csv"},
			{"table":"totals","folder":"by-branch","split_by":["branch"],"format":"csv"}
		]
	}`), &spec); err != nil {
		t.Fatal(err)
	}
	cache := data.NewCache(data.DefaultCacheBytes)
	for _, mode := range []string{"memory", "auto"} {
		t.Run(mode, func(t *testing.T) {
			spec.Storage = Storage{Mode: mode}
			if mode == "auto" {
				spec.Storage.MemoryBytes = 8192
				spec.Storage.DiskBytes = 256 << 10
			}
			output := t.TempDir()
			reader := &data.Reader{Cache: cache}
			result, err := Run(context.Background(), reader, spec, input, output)
			if err != nil {
				t.Fatal(err)
			}
			if result.SourceReads+reader.Stats.CacheHits != 4 || result.Rows != 12 || result.Files != 7 {
				t.Fatalf("unexpected pipeline receipt: %+v", result)
			}
			if mode == "auto" {
				if reader.Stats.CacheHits != 4 {
					t.Fatalf("expected to reuse all four inputs after moving to disk: %+v", reader.Stats)
				}
				if result.Storage != "disk" || result.DiskBytes <= 0 || result.DiskBytes > spec.Storage.DiskBytes {
					t.Fatalf("expected a bounded disk workspace after spilling: %+v", result)
				}
			} else if result.Storage != "memory" || result.DiskBytes != 0 || result.SourceReads != 4 {
				t.Fatalf("expected an in-memory workspace: %+v", result)
			}
			temps, err := filepath.Glob(filepath.Join(output, ".ofrt-data-*"))
			if err != nil || len(temps) != 0 {
				t.Fatalf("staging database was retained: %v, %v", temps, err)
			}
			totalRows := [][]string{{"branch", "entries", "total"}, {"North", "3", "5.30"}, {"South", "2", "2.21"}}
			checkCSV(t, filepath.Join(output, "totals.csv"), totalRows)
			checkCSV(t, filepath.Join(output, "unknown.csv"), [][]string{
				{"event", "sku", "branch", "units", "amount"}, {"E3", "M-00", "North", "1", "5.00"},
			})
			checkCSV(t, filepath.Join(output, "unsold.csv"), [][]string{
				{"sku", "description", "listed"}, {"Z-99", "Unused", "2026-11-03"},
			})
			checkWorkbook(t, filepath.Join(output, "joined.xlsx"))
			checkSplit(t, filepath.Join(output, "by-branch"), totalRows)
		})
	}
}

func TestDiskQuotaAndExactDecimalRejection(t *testing.T) {
	root := t.TempDir()
	write(t, filepath.Join(root, "huge.csv"), "large\n"+strings.Repeat("x", 40_000)+"\n")
	stage := t.TempDir()
	_, err := Run(context.Background(), &data.Reader{}, Spec{
		Storage: Storage{Mode: "disk", DiskBytes: 8192},
		Sources: []Source{{Name: "rows", Columns: []Column{{Name: "large", Type: "text"}}, Files: []Input{{Path: "huge.csv"}}}},
		Outputs: []Output{{Table: "rows", File: "out.csv"}},
	}, root, stage)
	if err == nil || !strings.Contains(err.Error(), "quota") {
		t.Fatalf("expected workspace quota error, got %v", err)
	}
	entries, err := os.ReadDir(stage)
	if err != nil || len(entries) != 0 {
		t.Fatalf("partial result or staging file remained: %v, %v", entries, err)
	}
	if _, err := data.ScaledInteger("9.999", 2); err == nil {
		t.Fatal("an inexact amount was accepted")
	}
	negative, err := data.ScaledInteger("-92233720368547758.08", 2)
	if err != nil || data.DecimalText(negative, 2) != "-92233720368547758.08" {
		t.Fatalf("minimum decimal did not round-trip: %v", err)
	}
}

func TestGroupedTotalsRejectOnlyAnOutOfRangeFinalSum(t *testing.T) {
	root := t.TempDir()
	input := filepath.Join(root, "amounts.csv")
	var spec Spec
	if err := json.Unmarshal([]byte(`{
		"sources":[{"name":"amounts","files":[{"path":"amounts.csv"}],"columns":[
			{"name":"bucket","type":"text"}, {"name":"count","type":"integer","nullable":true},
			{"name":"amount","type":"decimal","scale":2,"nullable":true}]}],
		"steps":[{"name":"totals","op":"group","input":"amounts","by":["bucket"],"totals":[
			{"name":"count","op":"sum","column":"count"},{"name":"amount","op":"sum","column":"amount"}]}],
		"outputs":[{"table":"totals","file":"totals.csv"}]
	}`), &spec); err != nil {
		t.Fatal(err)
	}
	stage := t.TempDir()
	const large = "bucket,count,amount\nA,9223372036854775807,92233720368547758.07\nA,1,0.01\n"
	write(t, input, large+"A,-1,-0.01\nB,-9223372036854775808,-92233720368547758.08\nB,-1,-0.01\nB,1,0.01\nEmpty,,\n")
	if _, err := Run(t.Context(), &data.Reader{}, spec, root, stage); err != nil {
		t.Fatal(err)
	}
	checkCSV(t, filepath.Join(stage, "totals.csv"), [][]string{
		{"bucket", "count", "amount"}, {"A", "9223372036854775807", "92233720368547758.07"},
		{"B", "-9223372036854775808", "-92233720368547758.08"}, {"Empty", "0", "0.00"},
	})
	write(t, input, large)
	if _, err := Run(t.Context(), &data.Reader{}, spec, root, t.TempDir()); err == nil || !strings.Contains(err.Error(), "group total exceeds the exact 64-bit range") {
		t.Fatalf("expected final total overflow, got %v", err)
	}
}

func TestSpillDuringImportPreservesRows(t *testing.T) {
	root, output := t.TempDir(), t.TempDir()
	var input strings.Builder
	input.WriteString("event,description\n")
	expected := [][]string{{"event", "description"}}
	for i := range 80 {
		event := fmt.Sprintf("E%04d", i)
		text := strings.Repeat(event, 110)
		fmt.Fprintf(&input, "%s,%s\n", event, text)
		expected = append(expected, []string{event, text})
	}
	write(t, filepath.Join(root, "events.csv"), input.String())
	result, err := Run(context.Background(), &data.Reader{}, Spec{
		Storage: Storage{Mode: "auto", MemoryBytes: 8192, DiskBytes: 256 << 10},
		Sources: []Source{{
			Name: "events",
			Columns: []Column{
				{Name: "event", Type: "text"},
				{Name: "description", Type: "text"},
			},
			Files: []Input{{Path: "events.csv"}},
		}},
		Outputs: []Output{{Table: "events", File: "events.csv"}},
	}, root, output)
	if err != nil {
		t.Fatal(err)
	}
	if result.Storage != "disk" || result.SourceReads != 1 || result.Rows != 80 {
		t.Fatalf("unexpected spill result: %+v", result)
	}
	checkCSV(t, filepath.Join(output, "events.csv"), expected)
}

func TestXLSXExportPreservesEscapedTextInExcel(t *testing.T) {
	input, output := t.TempDir(), t.TempDir()
	value := "0010 literal _x0001_ control \x01\r & <note>"
	write(t, filepath.Join(input, "notes.csv"), "Note\n\""+value+"\"\n")
	_, err := Run(t.Context(), &data.Reader{}, Spec{
		Sources: []Source{{Name: "notes", Columns: []Column{{Name: "Note", Type: "text"}}, Files: []Input{{Path: "notes.csv"}}}},
		Outputs: []Output{{Table: "notes", File: "notes.xlsx"}},
	}, input, output)
	if err != nil {
		t.Fatal(err)
	}
	book, err := excelize.OpenFile(filepath.Join(output, "notes.xlsx"), excelize.Options{RawCellValue: true})
	if err != nil {
		t.Fatal(err)
	}
	defer book.Close()
	text, err := book.GetCellValue("Sheet1", "A2")
	if err != nil || text != value {
		t.Fatalf("expected untruncated text %q, got %q and %v", value, text, err)
	}
}

func makeCatalog(t *testing.T, path string) {
	t.Helper()
	book := excelize.NewFile()
	defer book.Close()
	dateSystem := true
	if err := book.SetWorkbookProps(&excelize.WorkbookPropsOptions{Date1904: &dateSystem}); err != nil {
		t.Fatal(err)
	}
	epoch := time.Date(1904, 1, 1, 0, 0, 0, 0, time.UTC)
	values := [][]any{
		{"SKU", "Description", "Listed"},
		{"0010", "Widget", int(time.Date(2026, 11, 1, 0, 0, 0, 0, time.UTC).Sub(epoch).Hours() / 24)},
		{"B-05", "Bolts", int(time.Date(2026, 11, 2, 0, 0, 0, 0, time.UTC).Sub(epoch).Hours() / 24)},
		{"Z-99", "Unused", int(time.Date(2026, 11, 3, 0, 0, 0, 0, time.UTC).Sub(epoch).Hours() / 24)},
	}
	for n, row := range values {
		cell, err := excelize.CoordinatesToCellName(2, n+3)
		if err != nil {
			t.Fatal(err)
		}
		if err := book.SetSheetRow("Sheet1", cell, &row); err != nil {
			t.Fatal(err)
		}
	}
	if err := book.AddTable("Sheet1", &excelize.Table{Name: "Catalog", Range: "B3:D6"}); err != nil {
		t.Fatal(err)
	}
	if err := book.SetCellStr("Sheet1", "A8", "Unrelated owner note"); err != nil {
		t.Fatal(err)
	}
	if err := book.SaveAs(path); err != nil {
		t.Fatal(err)
	}
}

func write(t *testing.T, path, text string) {
	t.Helper()
	if err := os.WriteFile(path, []byte(text), 0o600); err != nil {
		t.Fatal(err)
	}
}

func checkCSV(t *testing.T, path string, expected [][]string) {
	t.Helper()
	file, err := os.Open(path)
	if err != nil {
		t.Fatal(err)
	}
	defer file.Close()
	rows, err := csv.NewReader(file).ReadAll()
	if err != nil || !reflect.DeepEqual(rows, expected) {
		t.Fatalf("%s: wanted %v, got %v (%v)", path, expected, rows, err)
	}
}

func checkWorkbook(t *testing.T, path string) {
	t.Helper()
	book, err := excelize.OpenFile(path, excelize.Options{RawCellValue: true})
	if err != nil {
		t.Fatal(err)
	}
	defer book.Close()
	rows, err := book.GetRows("Sheet1")
	expected := [][]string{
		{"event", "sku", "branch", "units", "amount", "right_sku", "right_description", "right_listed"},
		{"E1", "0010", "North", "2", "0.1", "0010", "Widget", "2026-11-01"},
		{"E2", "0010", "North", "1", "0.2", "0010", "Widget", "2026-11-01"},
		{"E3", "M-00", "North", "1", "5"},
		{"D1", "B-05", "South", "2", "1.01", "B-05", "Bolts", "2026-11-02"},
		{"E5", "B-05", "South", "1", "1.2", "B-05", "Bolts", "2026-11-02"},
		{"", "", "", "", "", "Z-99", "Unused", "2026-11-03"},
	}
	if err != nil || !reflect.DeepEqual(rows, expected) {
		t.Fatalf("unexpected joined workbook rows: %v, %v", rows, err)
	}
	table, err := ooxml.FindExcelTable(path, "Sheet1", "Result")
	if err != nil || table.Range != "A1:H7" {
		t.Fatalf("unexpected saved result table: %+v, %v", table, err)
	}
}

func checkSplit(t *testing.T, directory string, totals [][]string) {
	t.Helper()
	payload, err := os.ReadFile(filepath.Join(directory, "groups.json"))
	if err != nil {
		t.Fatal(err)
	}
	var index struct {
		Keys  []string    `json:"keys"`
		Files []splitFile `json:"files"`
	}
	if err := json.Unmarshal(payload, &index); err != nil {
		t.Fatal(err)
	}
	if !reflect.DeepEqual(index.Keys, []string{"branch"}) || len(index.Files) != 2 {
		t.Fatalf("unexpected split index: %+v", index)
	}
	for i, file := range index.Files {
		if len(file.Key) != 1 || file.Key[0] == nil || *file.Key[0] != totals[i+1][0] || file.Rows != 1 {
			t.Fatalf("unexpected group key or row count: %+v", file)
		}
		checkCSV(t, filepath.Join(directory, file.File), [][]string{totals[0], totals[i+1]})
	}
}

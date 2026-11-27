package data

import (
	"context"
	"errors"
	"fmt"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
	"officeroutines/internal/staging"
)

func TestOneWorkbookReadFansOutToSeveralProjections(t *testing.T) {
	path := filepath.Join(t.TempDir(), "catalog.xlsx")
	book := excelize.NewFile()
	defer book.Close()
	if _, err := book.NewSheet("History"); err != nil {
		t.Fatal(err)
	}
	for _, row := range []struct {
		sheet   string
		address string
		cell    []any
	}{
		{"Sheet1", "A1", []any{"SKU", "Price", "Note"}},
		{"Sheet1", "A2", []any{"0010", 0.10, "Café & notes\r end"}},
		{"Sheet1", "A4", []any{"0040", 0.20, "last"}},
		{"History", "D3", []any{"SKU", "Listed"}},
		{"History", "D4", []any{"0010", 4321}},
	} {
		if err := book.SetSheetRow(row.sheet, row.address, &row.cell); err != nil {
			t.Fatal(err)
		}
	}
	if err := book.AddTable("Sheet1", &excelize.Table{Name: "Catalog", Range: "A1:C4"}); err != nil {
		t.Fatal(err)
	}
	if err := book.AddTable("History", &excelize.Table{Name: "Dates", Range: "D3:E4"}); err != nil {
		t.Fatal(err)
	}
	yes := true
	if err := book.SetWorkbookProps(&excelize.WorkbookPropsOptions{Date1904: &yes}); err != nil {
		t.Fatal(err)
	}
	if err := book.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	cache := NewCache(DefaultCacheBytes)
	for round := 0; round < 2; round++ {
		reader := &Reader{Cache: cache}
		var table, sheet, history [][]string
		view := func(sheet, table string, columns []string, into *[][]string, metadata Format) Projection {
			metadata.Workbook, metadata.Date1904 = true, true
			return Projection{
				Selection: Selection{Path: path, Sheet: sheet, Table: table}, Columns: columns,
				Visit: func(_ int, row []string, format Format) error {
					if format != metadata {
						t.Errorf("workbook metadata: got %+v, want %+v", format, metadata)
					}
					*into = append(*into, row)
					return nil
				},
			}
		}
		if err := reader.ProjectAll(t.Context(), []Projection{
			view("", "catalog", []string{"SKU", "Price"}, &table, Format{Sheet: "Sheet1", Table: "Catalog"}),
			view("sheet1", "", []string{"Note"}, &sheet, Format{Sheet: "Sheet1"}),
			view("", "Dates", []string{"Listed"}, &history, Format{Sheet: "History", Table: "Dates", RowOffset: 2}),
		}); err != nil {
			t.Fatal(err)
		}
		if !reflect.DeepEqual(table, [][]string{{"0010", "0.1"}, {"0040", "0.2"}}) ||
			!reflect.DeepEqual(sheet, [][]string{{"Café & notes\r end"}, {"last"}}) ||
			!reflect.DeepEqual(history, [][]string{{"4321"}}) {
			t.Fatalf("unexpected projections: %q %q %q", table, sheet, history)
		}
		want := ReadStats{SourceReads: 1, WorksheetReads: 2, SavedSnapshots: 1}
		if round == 1 {
			want = ReadStats{SavedSnapshots: 1, CacheHits: 3}
		}
		if reader.Stats != want {
			t.Fatalf("round %d read accounting: got %+v, want %+v", round, reader.Stats, want)
		}
	}
}

func TestLargeSharedStringsUseTheScratchQuota(t *testing.T) {
	directory := t.TempDir()
	path := filepath.Join(directory, "strings.xlsx")
	book := excelize.NewFile()
	defer book.Close()
	if err := book.SetCellStr("Sheet1", "A1", "Name"); err != nil {
		t.Fatal(err)
	}
	const count = 3200
	notes := strings.Repeat("x", 400)
	for i := range count {
		if err := book.SetCellStr("Sheet1", fmt.Sprintf("A%d", i+2), fmt.Sprintf("%d %s", i, notes)); err != nil {
			t.Fatal(err)
		}
	}
	if err := book.SaveAs(path); err != nil {
		t.Fatal(err)
	}
	for _, budget := range []int64{512 << 10, 2 << 20} {
		scratch, err := staging.New(directory, budget)
		if err != nil {
			t.Fatal(err)
		}
		t.Cleanup(func() { _ = scratch.Close() })
		reader := &Reader{Scratch: scratch}
		seen := 0
		err = reader.Project(context.Background(), path, "Sheet1", []string{"Name"}, func(row int, fields []string) error {
			want := fmt.Sprintf("%d %s", seen, notes)
			if row != seen+2 || fields[0] != want {
				return fmt.Errorf("incorrect shared string in row %d", row)
			}
			seen++
			return nil
		})
		if budget < 1<<20 {
			if !errors.Is(err, staging.ErrLimit) || seen != 0 {
				t.Fatalf("expected a quota error before import, saw %d rows and %v", seen, err)
			}
		} else if err != nil || seen != count || scratch.Peak() <= 1<<20 {
			t.Fatalf("expected a complete spilled input, saw %d rows using %d bytes and %v", seen, scratch.Peak(), err)
		}
		if scratch.Peak() > budget {
			t.Fatalf("scratch exceeded quota %d: %d", budget, scratch.Peak())
		}
	}
}

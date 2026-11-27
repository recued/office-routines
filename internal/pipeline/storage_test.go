package pipeline

import (
	"errors"
	"strings"
	"testing"

	"officeroutines/internal/staging"
)

func TestSQLiteSortUsesMeteredScratch(t *testing.T) {
	for _, test := range []struct {
		name  string
		bytes int64
	}{
		{"exhausted", 64 << 10},
		{"fits", 8 << 20},
	} {
		t.Run(test.name, func(t *testing.T) {
			ctx := t.Context()
			scratch, err := staging.New(t.TempDir(), test.bytes)
			if err != nil {
				t.Fatal(err)
			}
			t.Cleanup(func() { _ = scratch.Close() })
			store, err := openWorkspace(ctx, scratch, Storage{Mode: "memory", MemoryBytes: 16 << 20, DiskBytes: test.bytes})
			if err != nil {
				t.Fatal(err)
			}
			t.Cleanup(func() { _ = store.close() })
			if err := store.exec(ctx, "PRAGMA cache_size=-32"); err != nil {
				t.Fatal(err)
			}
			run := &engine{store: store}
			table, err := run.newTable(ctx, []Column{{Name: "Value", Type: "text"}})
			if err != nil {
				t.Fatal(err)
			}
			if err := store.exec(ctx, "WITH RECURSIVE seq(n) AS (VALUES(5000) UNION ALL SELECT n-1 FROM seq WHERE n>1) "+
				table.insert()+" SELECT printf('%05d',n) || ? FROM seq", strings.Repeat("x", 512)); err != nil {
				t.Fatal(err)
			}
			var previous string
			count := 0
			err = run.readRows(ctx, table, "c0", func(row []any) error {
				value := row[0].(string)
				if value <= previous {
					t.Fatalf("values are out of order at row %d", count)
				}
				previous = value
				count++
				return nil
			})
			if test.name == "exhausted" {
				if !errors.Is(err, staging.ErrLimit) || count != 0 {
					t.Fatalf("expected the sort to fail at its scratch quota, got %d rows and %v", count, err)
				}
			} else if err != nil || count != 5000 || scratch.Peak() == 0 {
				t.Fatalf("expected a completed disk-backed sort, got %d rows at %d bytes and %v", count, scratch.Peak(), err)
			}
			if scratch.Peak() > test.bytes {
				t.Fatalf("sort crossed disk quota: %d > %d", scratch.Peak(), test.bytes)
			}
		})
	}
}

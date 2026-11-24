package data

import (
	"context"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"
)

func TestCacheVersionsAndProjections(t *testing.T) {
	cache := NewCache(4 << 10)
	file := filepath.Join(t.TempDir(), "orders.csv")
	writeInput(t, file, "id,quantity\n001,5\n")
	stat, err := os.Stat(file)
	if err != nil {
		t.Fatal(err)
	}
	project := func(columns []string, fresh bool, want []string, hit bool) {
		t.Helper()
		reader := &Reader{Cache: cache, Fresh: fresh}
		var got [][]string
		if err := reader.Project(context.Background(), file, "", columns, func(number int, row []string) error {
			if number != 2 {
				t.Fatalf("got physical row %d", number)
			}
			got = append(got, row)
			return nil
		}); err != nil {
			t.Fatal(err)
		}
		if len(got) != 1 || !reflect.DeepEqual(got[0], want) {
			t.Fatalf("got %q, want %q", got, want)
		}
		stats := ReadStats{SavedSnapshots: 1, SourceReads: 1}
		if hit {
			stats.SourceReads, stats.CacheHits = 0, 1
		}
		if reader.Stats != stats {
			t.Fatalf("got reads %+v, want %+v", reader.Stats, stats)
		}
	}
	project([]string{"id", "quantity"}, false, []string{"001", "5"}, false)
	project([]string{"id", "quantity"}, false, []string{"001", "5"}, true)
	project([]string{"quantity", "id"}, false, []string{"5", "001"}, false)
	project([]string{"id", "quantity"}, true, []string{"001", "5"}, false)
	writeInput(t, file, "id,quantity\n001,8\n")
	if err := os.Chtimes(file, stat.ModTime(), stat.ModTime()); err != nil {
		t.Fatal(err)
	}
	project([]string{"id", "quantity"}, false, []string{"001", "8"}, false)
	project([]string{"id", "quantity"}, false, []string{"001", "8"}, true)
}

func TestCacheEvictsAndSkipsOversizeInputs(t *testing.T) {
	cache := NewCache(540)
	dir := t.TempDir()
	for _, name := range []string{"a.csv", "b.csv", "c.csv"} {
		writeInput(t, filepath.Join(dir, name), "n\n1\n")
	}
	writeInput(t, filepath.Join(dir, "large.csv"), "n\n"+strings.Repeat("1", 500)+"\n")
	read := func(name string, hit, snapshots int) {
		t.Helper()
		reader := &Reader{Cache: cache}
		var count int
		if err := reader.Project(context.Background(), filepath.Join(dir, name), "", []string{"n"}, func(_ int, _ []string) error {
			count++
			return nil
		}); err != nil {
			t.Fatal(err)
		}
		if count != 1 || reader.Stats.CacheHits != hit || reader.Stats.SavedSnapshots != snapshots {
			t.Fatalf("incorrect rows or cache stats for %s: %d, %+v", name, count, reader.Stats)
		}
		if cache.bytes > cache.budget {
			t.Fatalf("cache exceeded its byte budget: %d > %d", cache.bytes, cache.budget)
		}
	}
	read("a.csv", 0, 1)
	read("b.csv", 0, 1)
	read("a.csv", 1, 1)
	read("c.csv", 0, 1)
	read("a.csv", 1, 1)
	read("b.csv", 0, 1)
	read("large.csv", 0, 0)
	read("large.csv", 0, 0)
}

func writeInput(t *testing.T, path, content string) {
	t.Helper()
	if err := os.WriteFile(path, []byte(content), 0o600); err != nil {
		t.Fatal(err)
	}
}

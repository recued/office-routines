package recipes

import (
	"encoding/json"
	"errors"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

func TestReplayRejectsIncompatibleDateSystemsBeforePublishing(t *testing.T) {
	root := t.TempDir()
	library, err := Open(filepath.Join(root, "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	makeWorkbook := func(name string, other bool) string {
		t.Helper()
		book := excelize.NewFile()
		defer book.Close()
		if err := book.SetWorkbookProps(&excelize.WorkbookPropsOptions{Date1904: &other}); err != nil {
			t.Fatal(err)
		}
		if err := book.SetSheetRow("Sheet1", "A1", &[]any{"SKU", "Due date"}); err != nil {
			t.Fatal(err)
		}
		if err := book.SetSheetRow("Sheet1", "A2", &[]any{"A01", 45000}); err != nil {
			t.Fatal(err)
		}
		format := "[$-409]yyyy-mm-dd"
		style, err := book.NewStyle(&excelize.Style{CustomNumFmt: &format})
		if err != nil {
			t.Fatal(err)
		}
		if err := book.SetCellStyle("Sheet1", "B2", "B2", style); err != nil {
			t.Fatal(err)
		}
		if err := book.AddTable("Sheet1", &excelize.Table{Name: "Stock", Range: "A1:B2"}); err != nil {
			t.Fatal(err)
		}
		path := filepath.Join(root, name)
		if err := book.SaveAs(path); err != nil {
			t.Fatal(err)
		}
		return path
	}
	standard, alternate := makeWorkbook("stock.xlsx", false), makeWorkbook("legacy.xlsx", true)
	recipe := Recipe{Version: 1, Table: "Stock", Key: "SKU", DateSystem: 1900, Changes: []Change{
		{Row: json.RawMessage(`"A01"`), Column: "Due date", Value: json.RawMessage(`46082`)},
	}}
	if err := library.Save("dated", recipe); err != nil {
		t.Fatal(err)
	}
	recipe.DateSystem = 0
	if err := library.Save("old", recipe); err != nil {
		t.Fatal(err)
	}
	if _, err := library.Apply(t.Context(), Options{Name: "dated", Files: []string{standard}, Preview: true}, nil); err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"dated", "old"} {
		files := []string{alternate}
		want := "source date system 1900, and the target uses 1904"
		if name == "old" {
			files = []string{standard}
			want = "date_system before replaying numeric dates"
		}
		for _, preview := range []bool{true, false} {
			output := filepath.Join(root, "unpublished")
			_, err := library.Apply(t.Context(), Options{Name: name, Files: files, Output: output, Preview: preview}, nil)
			if err == nil || !strings.Contains(err.Error(), want) {
				t.Fatalf("%s preview=%t yielded %v, wanted %q", name, preview, err, want)
			}
			if _, err := os.Stat(output); !errors.Is(err, os.ErrNotExist) {
				t.Fatalf("the rejected date was published: %v", err)
			}
		}
	}
}

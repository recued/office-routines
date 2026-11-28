package officecmd

import (
	"bytes"
	"context"
	"os"
	"path/filepath"
	"strings"
	"testing"
	"time"
)

// exportLive is a companion that hands over open documents in slices.
type exportLive struct {
	*fakeLive
	files   map[string][]byte // by format
	exports []string
}

func (e *exportLive) Export(_ context.Context, document, format string, write func([]byte) error) (int64, error) {
	e.exports = append(e.exports, document+" as "+format)
	content := e.files[format]
	for start := 0; start < len(content); start += 7 {
		if err := write(content[start:min(len(content), start+7)]); err != nil {
			return 0, err
		}
	}
	return int64(len(content)), nil
}

func newExportLive(t *testing.T) *exportLive {
	t.Helper()
	workbook, err := os.ReadFile(workbookPackage(t))
	if err != nil {
		t.Fatal(err)
	}
	return &exportLive{fakeLive: &fakeLive{connected: map[string]bool{}},
		files: map[string][]byte{"document": workbook, "pdf": []byte("%PDF-1.7\n1 0 obj << >> endobj\n%%EOF\n")}}
}

func TestACopyOfAClosedFileIsTheSavedFileAndNeverReplacesOne(t *testing.T) {
	file := workbookPackage(t)
	if err := os.Chmod(file, 0o640); err != nil {
		t.Fatal(err)
	}
	folder := t.TempDir()
	result, err := CopyDocument(t.Context(), Channels{}, file, filepath.Join(folder, "Copy.xlsx"))
	if err != nil || result.Live || result.Format != "document" || result.Note != "" {
		t.Fatalf("copy = %+v, %v", result, err)
	}
	original, _ := os.ReadFile(file)
	copied, err := os.ReadFile(result.To)
	if err != nil || !bytes.Equal(original, copied) || result.Bytes != int64(len(original)) {
		t.Fatalf("the copy holds %d bytes, not the %d saved", len(copied), len(original))
	}
	if info, _ := os.Stat(result.To); info.Mode().Perm() != 0o640 {
		t.Fatalf("the copy's mode = %v", info.Mode().Perm())
	}
	for name, to := range map[string]string{
		"an existing file":  result.To,
		"the file itself":   file,
		"another extension": filepath.Join(folder, "Copy.docx"),
		"no extension":      filepath.Join(folder, "Copy"),
		"a missing folder":  filepath.Join(folder, "missing", "Copy.xlsx"),
		"no destination":    "",
	} {
		if _, err := CopyDocument(t.Context(), Channels{}, file, to); err == nil {
			t.Errorf("%s: copied", name)
		}
	}
	if after, _ := os.ReadFile(result.To); !bytes.Equal(after, copied) {
		t.Fatal("a refused copy changed the earlier copy")
	}
	if entries, _ := os.ReadDir(folder); len(entries) != 1 {
		t.Fatalf("the folder holds %d entries; a refused copy left something behind", len(entries))
	}
}

func TestACopyOfAFileOpenWithoutItsPaneIsTheSavedFileAndSaysSo(t *testing.T) {
	file := workbookPackage(t)
	if err := os.WriteFile(filepath.Join(filepath.Dir(file), "~$Book.xlsx"), []byte("owner"), 0o600); err != nil {
		t.Fatal(err)
	}
	folder := t.TempDir()
	result, err := CopyDocument(t.Context(), Channels{}, file, filepath.Join(folder, "Copy.xlsx"))
	if err != nil || !strings.Contains(result.Note, "the copy is the saved file") {
		t.Fatalf("copy under Office = %+v, %v", result, err)
	}
	if _, err := CopyDocument(t.Context(), Channels{}, file, filepath.Join(folder, "Book.pdf")); err == nil ||
		!strings.Contains(err.Error(), "Open the pane there to make a PDF") {
		t.Fatalf("a PDF without the pane = %v", err)
	}
}

func TestADocumentOpenWithItsPaneIsCopiedAsItIsOnScreen(t *testing.T) {
	file := workbookPackage(t)
	live := newExportLive(t)
	live.connect(file)
	channels := Channels{Live: live}
	folder := t.TempDir()
	result, err := CopyDocument(t.Context(), channels, file, filepath.Join(folder, "On screen.xlsx"))
	if err != nil || !result.Live || result.Bytes != int64(len(live.files["document"])) {
		t.Fatalf("live copy = %+v, %v", result, err)
	}
	if copied, _ := os.ReadFile(result.To); !bytes.Equal(copied, live.files["document"]) {
		t.Fatal("the copy is not what the pane handed over")
	}
	pdf, err := CopyDocument(t.Context(), channels, file, filepath.Join(folder, "On screen.pdf"))
	if err != nil || pdf.Format != "pdf" || !pdf.Live {
		t.Fatalf("live PDF = %+v, %v", pdf, err)
	}
	if strings.Join(live.exports, ", ") != file+" as document, "+file+" as pdf" {
		t.Fatalf("exports = %v", live.exports)
	}
	live.files["pdf"] = []byte("<html>not a pdf</html>")
	if _, err := CopyDocument(t.Context(), channels, file, filepath.Join(folder, "Broken.pdf")); err == nil ||
		!strings.Contains(err.Error(), "complete PDF") {
		t.Fatalf("a broken PDF = %v", err)
	}
	live.files["document"] = []byte("PK not a package")
	if _, err := CopyDocument(t.Context(), channels, file, filepath.Join(folder, "Broken.xlsx")); err == nil {
		t.Fatal("a copy that is not an Office file counted")
	}
	if entries, _ := os.ReadDir(folder); len(entries) != 2 {
		t.Fatalf("the folder holds %d entries; a failed copy left something behind", len(entries))
	}
	if _, err := CopyDocument(t.Context(), Channels{Live: live.fakeLive}, file, filepath.Join(folder, "Older.xlsx")); err == nil ||
		!strings.Contains(err.Error(), "cannot copy a document open in Office") {
		t.Fatalf("a companion that cannot export = %v", err)
	}
}

func TestAPDFOfAClosedFileOpensItWithItsPaneFirst(t *testing.T) {
	file := workbookPackage(t)
	live := newExportLive(t)
	opened := 0
	channels := Channels{Live: live, ConnectTimeout: 3 * time.Second, Open: func(_ context.Context, path string) error {
		opened++
		go func() { time.Sleep(200 * time.Millisecond); live.connect(path) }()
		return nil
	}}
	result, err := CopyDocument(t.Context(), channels, file, filepath.Join(t.TempDir(), "Book.pdf"))
	if err != nil || opened != 1 || !result.Live || !strings.Contains(result.Note, "open in Excel to make the PDF") {
		t.Fatalf("PDF of a closed file = %+v, %v (opened %d)", result, err, opened)
	}
	copy, err := CopyDocument(t.Context(), Channels{}, workbookPackage(t), filepath.Join(t.TempDir(), "Book.xlsx"))
	if err != nil || copy.Live {
		t.Fatalf("a closed copy needs no Office: %+v, %v", copy, err)
	}
}

func TestAnAliasNamesTheDocumentToCopy(t *testing.T) {
	file := workbookPackage(t)
	live := newExportLive(t)
	live.connect(file)
	live.fakeLive.connected["weekly"] = true
	result, err := CopyDocument(t.Context(), Channels{Live: live}, "weekly", filepath.Join(t.TempDir(), "Weekly.pdf"))
	if err != nil || !result.Live || result.File != "weekly" {
		t.Fatalf("copy by alias = %+v, %v", result, err)
	}
	if _, err := CopyDocument(t.Context(), Channels{Live: live}, "unknown", filepath.Join(t.TempDir(), "X.pdf")); err == nil {
		t.Fatal("copied a document no pane registered")
	}
}

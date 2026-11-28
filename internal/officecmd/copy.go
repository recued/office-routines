package officecmd

import (
	"archive/zip"
	"bytes"
	"context"
	"crypto/sha256"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"

	"officeroutines/internal/filescope"
	"officeroutines/internal/ooxml"
)

// Exporter is a Live that can hand over a document open with its pane: the
// document as Office holds it, unsaved changes included ("document"), or a
// PDF that Office renders ("pdf").
type Exporter interface {
	Export(ctx context.Context, document, format string, write func([]byte) error) (int64, error)
}

// CopyResult is a copy OfficeRoutines made: where from and to, what it
// holds, and whether it came from the document open in Office.
type CopyResult struct {
	File   string `json:"file"`
	To     string `json:"to"`
	Format string `json:"format"`
	Bytes  int64  `json:"bytes"`
	Live   bool   `json:"live,omitempty"`
	Note   string `json:"note,omitempty"`
}

// mainParts names the part each kind of package cannot do without.
var mainParts = map[string]string{".xlsx": "xl/workbook.xml", ".docx": "word/document.xml", ".pptx": "ppt/presentation.xml"}

// CopyDocument copies file to a new path. A path ending in .pdf gets a PDF
// that Office renders; any other keeps the file's own extension. A document
// open in Office with its pane is copied as it is on screen, unsaved changes
// included, and stays open as it was. A closed file is copied as saved; for a
// PDF it is opened in Office with its pane first. A copy never replaces an
// existing file, and it counts only once it reads back as what it should be.
func CopyDocument(ctx context.Context, channels Channels, file, to string) (CopyResult, error) {
	source, document, live, err := copySource(ctx, channels, file)
	if err != nil {
		return CopyResult{}, err
	}
	extension := strings.ToLower(filepath.Ext(source))
	if live && extension == "" {
		extension = ooxml.App(document.App).Extension()
	}
	pdf := strings.EqualFold(filepath.Ext(to), ".pdf")
	if !pdf && !strings.EqualFold(filepath.Ext(to), extension) {
		return CopyResult{}, fmt.Errorf("name the copy with the file's own extension, %s, or with .pdf for a PDF", extension)
	}
	destination, err := copyDestination(ctx, to, source)
	if err != nil {
		return CopyResult{}, err
	}
	result := CopyResult{File: file, To: destination, Format: "document", Live: live}
	if pdf {
		result.Format = "pdf"
	}
	if !live {
		if _, open := ownerFile(source); open {
			if pdf {
				return CopyResult{}, fmt.Errorf("%s is open in %s without its OfficeRoutines pane. Open the pane there to make a PDF of it",
					filepath.Base(source), appName(source))
			}
			result.Note = fmt.Sprintf("%s is open in %s without its OfficeRoutines pane, so the copy is the saved file, without changes made there since it was saved.",
				filepath.Base(source), appName(source))
		}
		if !pdf {
			result.Bytes, err = copySaved(source, destination)
			return result, err
		}
		// Only Office renders a PDF, so a closed file opens there with its pane.
		opened, note, err := openWithPane(ctx, channels, source)
		if err != nil {
			return CopyResult{}, err
		}
		document, result.Live = opened, true
		result.Note = strings.TrimSpace(note + fmt.Sprintf(" %s is open in %s to make the PDF.", filepath.Base(source), appName(source)))
	}
	exporter, ok := channels.Live.(Exporter)
	if !ok {
		return CopyResult{}, fmt.Errorf("this OfficeRoutines companion cannot copy a document open in Office. Update OfficeRoutines")
	}
	result.Bytes, err = publish(destination, 0o644, func(output io.Writer) error {
		_, err := exporter.Export(ctx, document.Path, result.Format, func(slice []byte) error {
			_, err := output.Write(slice)
			return err
		})
		return err
	}, func(copied string) error {
		if pdf {
			return checkPDF(copied)
		}
		return checkPackage(copied, extension)
	})
	return result, err
}

// copySource finds what to copy: a document open with its pane, named by
// alias or path, or a saved file.
func copySource(ctx context.Context, channels Channels, file string) (string, OpenDocument, bool, error) {
	if byAlias(file) {
		document, ok := connected(ctx, channels, file)
		if !ok {
			return "", OpenDocument{}, false, noAlias(file)
		}
		return document.Path, document, true, nil
	}
	path, err := savedFile(ctx, file)
	if err != nil {
		return "", OpenDocument{}, false, err
	}
	if document, ok := connected(ctx, channels, path); ok {
		return path, document, true, nil
	}
	return path, OpenDocument{}, false, nil
}

func copyDestination(ctx context.Context, to, source string) (string, error) {
	if to == "" {
		return "", fmt.Errorf("name the new file for the copy")
	}
	path, err := filescope.Destination(ctx, to)
	if err != nil {
		return "", err
	}
	if path, err = filepath.Abs(path); err != nil {
		return "", err
	}
	if source != "" && filepath.Clean(path) == filepath.Clean(source) {
		return "", fmt.Errorf("name a new file for the copy, not the file itself")
	}
	if _, err := os.Lstat(path); !errors.Is(err, os.ErrNotExist) {
		return "", fmt.Errorf("%s already exists. Name a new file", filepath.Base(path))
	}
	if info, err := os.Stat(filepath.Dir(path)); err != nil || !info.IsDir() {
		return "", fmt.Errorf("the folder for %s does not exist", filepath.Base(path))
	}
	return path, nil
}

// copySaved copies a saved file, and checks the copy holds the bytes the
// source had both before and after.
func copySaved(source, destination string) (int64, error) {
	before, err := digestFile(source)
	if err != nil {
		return 0, err
	}
	info, err := os.Stat(source)
	if err != nil {
		return 0, err
	}
	return publish(destination, info.Mode().Perm(), func(output io.Writer) error {
		input, err := os.Open(source)
		if err != nil {
			return err
		}
		defer input.Close()
		_, err = io.Copy(output, input)
		return err
	}, func(copied string) error {
		after, err := digestFile(source)
		if err != nil {
			return err
		}
		written, err := digestFile(copied)
		if err != nil {
			return err
		}
		if !bytes.Equal(before, after) {
			return fmt.Errorf("%s changed while it was copied", filepath.Base(source))
		}
		if !bytes.Equal(written, before) {
			return fmt.Errorf("the copy did not read back as %s", filepath.Base(source))
		}
		return nil
	})
}

// publish writes a file beside destination, checks it, and links it into
// place, so a file that appeared at destination meanwhile is never replaced.
func publish(destination string, mode os.FileMode, write func(io.Writer) error, check func(string) error) (int64, error) {
	temporary, err := os.CreateTemp(filepath.Dir(destination), ".ofrt-copy-*")
	if err != nil {
		return 0, err
	}
	defer os.Remove(temporary.Name())
	counter := &countingWriter{target: temporary}
	err = write(counter)
	if err := errors.Join(err, temporary.Sync(), temporary.Close()); err != nil {
		return 0, err
	}
	if err := check(temporary.Name()); err != nil {
		return 0, err
	}
	if err := os.Chmod(temporary.Name(), mode); err != nil {
		return 0, err
	}
	if err := os.Link(temporary.Name(), destination); err != nil {
		if errors.Is(err, os.ErrExist) {
			return 0, fmt.Errorf("%s already exists. Name a new file", filepath.Base(destination))
		}
		// Some filesystems have no hard links; an exclusive create still
		// refuses an existing file.
		if err := copyExclusive(temporary.Name(), destination, mode); err != nil {
			return 0, err
		}
	}
	return counter.written, nil
}

func copyExclusive(source, destination string, mode os.FileMode) error {
	input, err := os.Open(source)
	if err != nil {
		return err
	}
	defer input.Close()
	output, err := os.OpenFile(destination, os.O_WRONLY|os.O_CREATE|os.O_EXCL, mode)
	if err != nil {
		if errors.Is(err, os.ErrExist) {
			return fmt.Errorf("%s already exists. Name a new file", filepath.Base(destination))
		}
		return err
	}
	_, err = io.Copy(output, input)
	if err := errors.Join(err, output.Sync(), output.Close()); err != nil {
		os.Remove(destination)
		return err
	}
	return nil
}

type countingWriter struct {
	target  io.Writer
	written int64
}

func (w *countingWriter) Write(p []byte) (int, error) {
	n, err := w.target.Write(p)
	w.written += int64(n)
	return n, err
}

func digestFile(path string) ([]byte, error) {
	file, err := os.Open(path)
	if err != nil {
		return nil, err
	}
	defer file.Close()
	hash := sha256.New()
	if _, err := io.Copy(hash, file); err != nil {
		return nil, err
	}
	return hash.Sum(nil), nil
}

// checkPackage checks a copied document opens as its kind of Office package.
func checkPackage(path, extension string) error {
	archive, err := zip.OpenReader(path)
	if err != nil {
		return fmt.Errorf("the copy is not an Office file: %w", err)
	}
	defer archive.Close()
	found := map[string]bool{}
	for _, entry := range archive.File {
		found[entry.Name] = true
	}
	if !found["[Content_Types].xml"] || !found[mainParts[extension]] {
		return fmt.Errorf("the copy is not a complete %s file", extension)
	}
	return nil
}

// checkPDF checks a copy starts and ends as a PDF does.
func checkPDF(path string) error {
	content, err := os.ReadFile(path)
	if err != nil {
		return err
	}
	tail := content[max(0, len(content)-2048):]
	if !bytes.HasPrefix(content, []byte("%PDF-")) || !bytes.Contains(tail, []byte("%%EOF")) {
		return fmt.Errorf("Office did not hand over a complete PDF")
	}
	return nil
}

//go:build darwin || linux || windows

package jobs

import (
	"context"
	"errors"
	"os"
	"path/filepath"
	"testing"
)

func TestBundleKeepsAnExistingDestination(t *testing.T) {
	root := t.TempDir()
	output := filepath.Join(root, "output")
	if err := os.Mkdir(output, 0o700); err != nil {
		t.Fatal(err)
	}
	writeResult := func(dir string) error {
		return os.WriteFile(filepath.Join(dir, "first.docx"), []byte("complete"), 0o600)
	}
	if err := writeBundle(context.Background(), output, writeResult); err == nil {
		t.Fatal("an existing directory was replaced")
	}
	entries, err := os.ReadDir(output)
	if err != nil || len(entries) != 0 {
		t.Fatalf("existing destination was modified: %v, %v", entries, err)
	}
	entries, err = os.ReadDir(root)
	if err != nil || len(entries) != 1 {
		t.Fatalf("temporary output was retained: %v, %v", entries, err)
	}
}

func TestBundlePublishesOnlyAfterAllOutputsPass(t *testing.T) {
	root := t.TempDir()
	output := filepath.Join(root, "output")
	failure := errors.New("verification of second artifact failed")
	writeFirst := func(dir string) error {
		return os.WriteFile(filepath.Join(dir, "first.docx"), []byte("complete"), 0o600)
	}
	err := writeBundle(context.Background(), output, func(dir string) error {
		if err := writeFirst(dir); err != nil {
			return err
		}
		return failure
	})
	if !errors.Is(err, failure) {
		t.Fatalf("expected preparation error, got %v", err)
	}
	entries, err := os.ReadDir(root)
	if err != nil || len(entries) != 0 {
		t.Fatalf("partial or temporary output is visible: %v, %v", entries, err)
	}
	if err := writeBundle(context.Background(), output, writeFirst); err != nil {
		t.Fatal(err)
	}
	content, err := os.ReadFile(filepath.Join(output, "first.docx"))
	if err != nil || string(content) != "complete" {
		t.Fatalf("published output did not match: %q, %v", content, err)
	}
}

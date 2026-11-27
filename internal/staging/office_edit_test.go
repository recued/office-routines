package staging

import (
	"errors"
	"os"
	"path/filepath"
	"testing"
)

func TestOfficeEditDiscardsPartialBackendOutput(t *testing.T) {
	file := filepath.Join(t.TempDir(), "source.xlsx")
	if err := os.WriteFile(file, []byte("original"), 0o600); err != nil {
		t.Fatal(err)
	}
	failure := errors.New("backend stopped after a write")
	err := EditOfficeFile(t.Context(), file, func(working string) error {
		if err := os.WriteFile(working, []byte("partial output"), 0o600); err != nil {
			return err
		}
		return failure
	})
	if !errors.Is(err, failure) {
		t.Fatal(err)
	}
	got, err := os.ReadFile(file)
	if err != nil || string(got) != "original" {
		t.Fatalf("failed edit left %q: %v", got, err)
	}
}

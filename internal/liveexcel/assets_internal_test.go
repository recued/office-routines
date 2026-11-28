package liveexcel

import (
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"
)

// Every module the pane is built from, and each static file, must be served
// and installed: a pane module the companion does not serve stops the pane
// loading, as office-commands.js once did.
func TestThePaneIsServedAndInstalledWholeFromItsSources(t *testing.T) {
	addin := filepath.Join("..", "..", "excel-addin")
	var expected []string
	sources, err := filepath.Glob(filepath.Join(addin, "src", "*.ts"))
	if err != nil || len(sources) == 0 {
		t.Fatalf("pane sources: %v, %v", sources, err)
	}
	for _, source := range sources {
		if !strings.HasSuffix(source, ".d.ts") {
			expected = append(expected, strings.TrimSuffix(filepath.Base(source), ".ts")+".js")
		}
	}
	static, err := os.ReadDir(filepath.Join(addin, "static"))
	if err != nil {
		t.Fatal(err)
	}
	for _, entry := range static {
		expected = append(expected, entry.Name())
	}
	installer, err := os.ReadFile(filepath.Join("..", "..", "windows", "install.ps1"))
	if err != nil {
		t.Fatal(err)
	}
	for _, name := range expected {
		if !slices.Contains(assetFiles, name) {
			t.Errorf("the companion does not serve %s", name)
		}
		if !strings.Contains(string(installer), "'"+name+"'") {
			t.Errorf("windows/install.ps1 does not install %s", name)
		}
	}
	for _, name := range assetFiles {
		if !slices.Contains(expected, name) {
			t.Errorf("the companion serves %s, which the pane is not built with", name)
		}
	}
}

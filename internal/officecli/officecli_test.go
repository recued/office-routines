package officecli

import (
	"errors"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"
	"testing"
)

func TestResolveSkipsSameNameWrapper(t *testing.T) {
	name := testBackendName(t)
	root := t.TempDir()
	t.Chdir(root)
	wrapper := filepath.Join(root, name)
	realDir := filepath.Join(root, "backend")
	real := writeTestBackend(t, realDir, name)
	self := writeTestBackend(t, root, "ofrt.exe")
	selfFile, err := os.Stat(self)
	if err != nil {
		t.Fatal(err)
	}
	alias := os.Symlink
	if runtime.GOOS == "windows" {
		alias = os.Link
	}
	if err := alias(self, wrapper); err != nil {
		t.Fatal(err)
	}
	t.Setenv("PATH", strings.Join([]string{root, realDir}, string(os.PathListSeparator)))
	if path, err := resolveBackend(selfFile, ""); err != nil || path != real {
		t.Fatalf("resolved backend = %q, %v, want %q", path, err, real)
	}

	if _, err := resolveBackend(selfFile, wrapper); !errors.Is(err, errOwnExecutable) {
		t.Fatalf("explicit self reference = %v, want self-resolution error", err)
	}
	if _, err := resolveBackend(selfFile, filepath.Join(root, "missing")); err == nil {
		t.Fatal("a missing explicit backend must fail even when PATH has OfficeCLI")
	}
}

func TestResolveUsesInstalledBackendWithoutPath(t *testing.T) {
	name := testBackendName(t)
	root := t.TempDir()
	t.Chdir(root)
	t.Setenv("PATH", "")
	dir := filepath.Join(root, ".local", "bin")
	if runtime.GOOS == "windows" {
		t.Setenv("LOCALAPPDATA", root)
		dir = filepath.Join(root, "OfficeCli")
	} else {
		t.Setenv("HOME", root)
	}
	real := writeTestBackend(t, dir, name)
	if path, err := Resolve(); err != nil || path != real {
		t.Fatalf("Resolve() = %q, %v, want %q", path, err, real)
	}
}

func TestResolveRejectsImplicitRelativeBackend(t *testing.T) {
	name := testBackendName(t)
	root := t.TempDir()
	t.Setenv("GODEBUG", "execerrdot=1")
	t.Setenv("PATH", "relative")
	t.Chdir(root)
	writeTestBackend(t, filepath.Join(root, "relative"), name)
	if _, err := Resolve(); !errors.Is(err, exec.ErrDot) {
		t.Fatalf("relative PATH backend = %v, want %v", err, exec.ErrDot)
	}
}

func testBackendName(t *testing.T) string {
	t.Helper()
	t.Setenv("OFRT_OFFICECLI", "")
	if runtime.GOOS == "windows" {
		t.Setenv("PATHEXT", ".EXE;.CMD")
		return "officecli.exe"
	}
	return "officecli"
}

func writeTestBackend(t *testing.T, dir, name string) string {
	t.Helper()
	if err := os.MkdirAll(dir, 0o700); err != nil {
		t.Fatal(err)
	}
	path := filepath.Join(dir, name)
	if err := os.WriteFile(path, nil, 0o700); err != nil {
		t.Fatal(err)
	}
	return path
}

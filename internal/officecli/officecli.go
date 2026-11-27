package officecli

import (
	"errors"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"

	"officeroutines/internal/appconfig"
)

var errOwnExecutable = errors.New("OfficeCLI resolves to OfficeRoutines. Set OFRT_OFFICECLI to the installed OfficeCLI executable")

// Resolve locates the separately installed OfficeCLI executable.
func Resolve() (string, error) {
	self, err := os.Executable()
	if err != nil {
		return "", err
	}
	selfFile, err := os.Stat(self)
	if err != nil {
		return "", err
	}
	return resolveBackend(selfFile, appconfig.Env("OFFICECLI"))
}

func resolveBackend(selfFile os.FileInfo, override string) (string, error) {
	if override != "" {
		return lookupBackend(override, selfFile)
	}

	const name = "officecli"
	path, err := lookupBackend(name, selfFile)
	switch {
	case err == nil:
		return path, nil
	case errors.Is(err, errOwnExecutable):
		// A same-name wrapper can shadow the backend on PATH.
		if path := findInDirectories(name, selfFile, filepath.SplitList(os.Getenv("PATH"))); path != "" {
			return path, nil
		}
	case !errors.Is(err, exec.ErrNotFound):
		return "", err
	}
	if path := findInDirectories(name, selfFile, installDirectories()); path != "" {
		return path, nil
	}
	return "", err
}

func lookupBackend(name string, self os.FileInfo) (string, error) {
	path, err := exec.LookPath(name)
	if err != nil && !errors.Is(err, exec.ErrDot) {
		return "", fmt.Errorf("find OfficeCLI (%s): %w", name, err)
	}
	// Even when LookPath flags a relative result, identify an alias to this
	// process so automatic lookup can continue through absolute directories.
	backendFile, statErr := os.Stat(path)
	if statErr != nil {
		return "", statErr
	}
	if os.SameFile(self, backendFile) {
		return "", errOwnExecutable
	}
	if err != nil {
		return "", fmt.Errorf("find OfficeCLI (%s): %w", name, err)
	}
	return filepath.Abs(path)
}

func findInDirectories(name string, self os.FileInfo, dirs []string) string {
	for _, dir := range dirs {
		if !filepath.IsAbs(dir) {
			continue
		}
		if path, err := lookupBackend(filepath.Join(dir, name), self); err == nil {
			return path
		}
	}
	return ""
}

func installDirectories() []string {
	if runtime.GOOS == "windows" {
		return []string{filepath.Join(os.Getenv("LOCALAPPDATA"), "OfficeCli")}
	}
	home, _ := os.UserHomeDir()
	dirs := []string{filepath.Join(home, ".local", "bin")}
	if runtime.GOOS == "darwin" {
		dirs = append(dirs, "/opt/homebrew/bin", "/usr/local/bin")
	}
	return dirs
}

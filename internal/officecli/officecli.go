package officecli

import (
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
)

// Resolve locates the separately installed OfficeCLI executable.
func Resolve() (string, error) {
	name := os.Getenv("OFFICERELAY_OFFICECLI")
	if name == "" {
		name = "officecli"
	}
	path, err := exec.LookPath(name)
	if err != nil {
		return "", fmt.Errorf("find OfficeCLI (%s): %w", name, err)
	}
	path, err = filepath.Abs(path)
	if err != nil {
		return "", err
	}
	self, err := os.Executable()
	if err != nil {
		return "", err
	}
	selfFile, err := os.Stat(self)
	if err != nil {
		return "", err
	}
	backendFile, err := os.Stat(path)
	if err != nil {
		return "", err
	}
	if os.SameFile(selfFile, backendFile) {
		return "", fmt.Errorf("OfficeCLI resolves to OfficeRelay. Set OFFICERELAY_OFFICECLI to the installed OfficeCLI executable")
	}
	return path, nil
}

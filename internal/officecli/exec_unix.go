//go:build darwin || linux

package officecli

import (
	"os"
	"syscall"
)

// Passthrough replaces OfficeRoutines so OfficeCLI receives the original streams
// and process signals directly.
func Passthrough(path string, args []string) (int, error) {
	return 1, syscall.Exec(path, append([]string{path}, args...), os.Environ())
}

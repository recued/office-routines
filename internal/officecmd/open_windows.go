package officecmd

import (
	"context"
	"os/exec"
)

// DefaultOpener opens a file in the app Windows associates with it, which is
// its Office app where Office is installed.
func DefaultOpener(ctx context.Context, path string) error {
	return exec.CommandContext(ctx, "explorer.exe", path).Start()
}

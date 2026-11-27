package officecmd

import (
	"context"
	"os/exec"
)

// DefaultOpener opens a file in its Office app on macOS.
func DefaultOpener(ctx context.Context, path string) error {
	return exec.CommandContext(ctx, "/usr/bin/open", "-a", "Microsoft "+appName(path), path).Run()
}

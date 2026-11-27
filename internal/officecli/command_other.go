//go:build !windows

package officecli

import (
	"context"
	"os/exec"
)

func backendCommand(ctx context.Context, path string, args ...string) (*exec.Cmd, error) {
	return exec.CommandContext(ctx, path, args...), nil
}

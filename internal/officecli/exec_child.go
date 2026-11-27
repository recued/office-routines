//go:build !darwin && !linux

package officecli

import (
	"context"
	"errors"
	"os"
	"os/exec"
)

func Passthrough(path string, args []string) (int, error) {
	command, err := backendCommand(context.Background(), path, args...)
	if err != nil {
		return 1, err
	}
	command.Stdin = os.Stdin
	command.Stdout = os.Stdout
	command.Stderr = os.Stderr
	err = runPassthrough(command)
	if err == nil {
		return 0, nil
	}
	var failure *exec.ExitError
	if errors.As(err, &failure) {
		return failure.ExitCode(), nil
	}
	return 1, err
}

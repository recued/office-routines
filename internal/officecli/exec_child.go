//go:build !darwin && !linux

package officecli

import (
	"errors"
	"os"
	"os/exec"
)

func Passthrough(path string, args []string) (int, error) {
	command := exec.Command(path, args...)
	command.Stdin = os.Stdin
	command.Stdout = os.Stdout
	command.Stderr = os.Stderr
	err := command.Run()
	if err == nil {
		return 0, nil
	}
	var failure *exec.ExitError
	if errors.As(err, &failure) {
		return failure.ExitCode(), nil
	}
	return 1, err
}

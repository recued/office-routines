//go:build !darwin && !linux

package officecli

import (
	"errors"
	"os"
	"os/exec"
	"os/signal"
	"runtime"
)

func Passthrough(path string, args []string) (int, error) {
	command := exec.Command(path, args...)
	command.Stdin = os.Stdin
	command.Stdout = os.Stdout
	command.Stderr = os.Stderr
	if runtime.GOOS == "windows" {
		// OfficeCLI shares the console and receives Ctrl+C and Ctrl+Break itself.
		// Keep the wrapper alive until OfficeCLI can return its own exit status.
		interrupted := make(chan os.Signal, 1)
		signal.Notify(interrupted, os.Interrupt)
		defer signal.Stop(interrupted)
	}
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

//go:build !darwin && !linux && !windows

package officecli

import "os/exec"

func runPassthrough(command *exec.Cmd) error {
	return command.Run()
}

//go:build darwin || linux || freebsd || openbsd || netbsd || dragonfly

package recipes

import (
	"fmt"
	"os"

	"golang.org/x/sys/unix"
)

func lockWorkbook(file *os.File) error {
	if err := unix.Flock(int(file.Fd()), unix.LOCK_EX|unix.LOCK_NB); err != nil {
		return fmt.Errorf("lock workbook for in-place replay: %w", err)
	}
	return nil
}

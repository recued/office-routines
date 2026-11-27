//go:build darwin || linux || freebsd || openbsd || netbsd || dragonfly

package staging

import (
	"fmt"
	"os"

	"golang.org/x/sys/unix"
)

func openLockedOfficeFile(path string) (*os.File, error) {
	file, err := os.OpenFile(path, os.O_RDWR, 0)
	if err != nil {
		return nil, err
	}
	if err := unix.Flock(int(file.Fd()), unix.LOCK_EX|unix.LOCK_NB); err != nil {
		file.Close()
		return nil, fmt.Errorf("lock Office file for editing: %w", err)
	}
	return file, nil
}

func preserveReplacementAccess(*os.File, string) error {
	return nil
}

//go:build !darwin && !linux && !freebsd && !openbsd && !netbsd && !dragonfly && !windows

package staging

import (
	"fmt"
	"os"
)

func openLockedOfficeFile(string) (*os.File, error) {
	return nil, fmt.Errorf("saved Office edits require an exclusive lock on this platform")
}

func preserveReplacementAccess(*os.File, string) error {
	return nil
}

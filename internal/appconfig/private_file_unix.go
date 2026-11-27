//go:build !windows

package appconfig

import (
	"errors"
	"os"
)

func checkPrivate(_ *os.File, info os.FileInfo) error {
	return checkPrivateDirectory("", info)
}

func checkPrivateDirectory(_ string, info os.FileInfo) error {
	if info.Mode().Perm()&0o077 != 0 {
		return errors.New("permissions grant access beyond the owner")
	}
	return nil
}

// The Go temp constructors use 0600 for files and 0700 for directories.
func protectPrivate(string, bool) error { return nil }

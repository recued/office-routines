package publish

import "golang.org/x/sys/unix"

// MoveNew atomically moves a file or directory to an unused path.
func MoveNew(source, target string) error {
	return unix.RenameatxNp(unix.AT_FDCWD, source, unix.AT_FDCWD, target, unix.RENAME_EXCL)
}

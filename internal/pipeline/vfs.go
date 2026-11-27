package pipeline

import (
	"errors"
	"fmt"
	"os"
	"path/filepath"

	sqlite "github.com/ncruces/go-sqlite3"
	"github.com/ncruces/go-sqlite3/vfs"
	"officeroutines/internal/staging"
)

// All databases in this VFS belong to one job and have one connection.
// SQLite also uses it for unnamed sorter and temporary database files.
type workspaceVFS struct{ area *staging.Area }

func (fs workspaceVFS) FullPathname(name string) (string, error) {
	if filepath.IsLocal(name) && filepath.Base(name) == name {
		return filepath.Join(fs.area.Dir(), name), nil
	}
	if filepath.IsAbs(name) && filepath.Dir(name) == fs.area.Dir() && name == filepath.Clean(name) {
		return name, nil
	}
	return "", fmt.Errorf("SQLite file is outside the job workspace")
}

func (fs workspaceVFS) Open(name string, flags vfs.OpenFlag) (vfs.File, vfs.OpenFlag, error) {
	if name == "" {
		file, err := fs.area.Create("sqlite-temp-*")
		if err != nil {
			return nil, 0, sqliteFileError(err)
		}
		return &workspaceFile{File: file, temporary: true}, flags, nil
	}
	path, err := fs.FullPathname(name)
	if err != nil {
		return nil, 0, err
	}
	mode := os.O_RDONLY
	if flags&vfs.OPEN_READWRITE != 0 {
		mode |= os.O_RDWR
	}
	if flags&vfs.OPEN_CREATE != 0 {
		mode |= os.O_CREATE
	}
	if flags&vfs.OPEN_EXCLUSIVE != 0 {
		mode |= os.O_EXCL
	}
	file, err := fs.area.Open(filepath.Base(path), mode)
	if err != nil {
		return nil, 0, sqliteFileError(err)
	}
	return &workspaceFile{File: file, temporary: flags&vfs.OPEN_DELETEONCLOSE != 0}, flags, nil
}

func (fs workspaceVFS) Access(name string, _ vfs.AccessFlag) (bool, error) {
	path, err := fs.FullPathname(name)
	if err != nil {
		return false, err
	}
	return fs.area.Exists(filepath.Base(path)), nil
}

func (fs workspaceVFS) Delete(name string, _ bool) error {
	path, err := fs.FullPathname(name)
	if err != nil {
		return err
	}
	return fs.area.Remove(filepath.Base(path))
}

type workspaceFile struct {
	*staging.File
	temporary bool
}

func (file *workspaceFile) WriteAt(payload []byte, position int64) (int, error) {
	n, err := file.File.WriteAt(payload, position)
	return n, sqliteFileError(err)
}

func (file *workspaceFile) Truncate(size int64) error {
	return sqliteFileError(file.File.Truncate(size))
}

func (file *workspaceFile) Close() error {
	if file.temporary {
		return file.Remove()
	}
	return file.File.Close()
}

func (file *workspaceFile) Sync(vfs.SyncFlag) error                         { return file.File.Sync() }
func (file *workspaceFile) Lock(vfs.LockLevel) error                        { return nil }
func (file *workspaceFile) Unlock(vfs.LockLevel) error                      { return nil }
func (file *workspaceFile) CheckReservedLock() (bool, error)                { return false, nil }
func (file *workspaceFile) SectorSize() int                                 { return pageSize }
func (file *workspaceFile) DeviceCharacteristics() vfs.DeviceCharacteristic { return 0 }

func sqliteFileError(err error) error {
	if errors.Is(err, staging.ErrLimit) {
		return sqlite.FULL
	}
	return err
}

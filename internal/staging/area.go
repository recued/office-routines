// Package staging meters disposable files in a private job directory.
package staging

import (
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"sync"
)

var ErrLimit = errors.New("temporary disk quota reached")

type Area struct {
	dir   string
	limit int64

	mu    sync.Mutex
	files map[string]int64
	used  int64
	peak  int64
	full  bool
}

func New(parent string, limit int64) (*Area, error) {
	if limit < 0 {
		return nil, fmt.Errorf("temporary disk quota cannot be negative")
	}
	if parent != "" {
		absolute, err := filepath.Abs(parent)
		if err != nil {
			return nil, err
		}
		parent = absolute
	}
	dir, err := os.MkdirTemp(parent, ".officerelay-data-")
	if err != nil {
		return nil, err
	}
	return &Area{dir: dir, limit: limit, files: make(map[string]int64)}, nil
}

func (a *Area) Dir() string { return a.dir }

// Close is called after the owners of all open files have closed them.
func (a *Area) Close() error { return os.RemoveAll(a.dir) }

func (a *Area) Peak() int64 {
	a.mu.Lock()
	defer a.mu.Unlock()
	return a.peak
}

func (a *Area) Full() bool {
	a.mu.Lock()
	defer a.mu.Unlock()
	return a.full
}

func (a *Area) Create(pattern string) (*File, error) {
	f, err := os.CreateTemp(a.dir, pattern)
	if err != nil {
		return nil, err
	}
	name := filepath.Base(f.Name())
	a.mu.Lock()
	a.files[name] = 0
	a.mu.Unlock()
	return &File{file: f, area: a, name: name}, nil
}

func (a *Area) Open(name string, flags int) (*File, error) {
	if !localName(name) {
		return nil, fmt.Errorf("invalid staging file name %q", name)
	}
	a.mu.Lock()
	defer a.mu.Unlock()
	f, err := os.OpenFile(filepath.Join(a.dir, name), flags, 0o600)
	if err != nil {
		return nil, err
	}
	if _, ok := a.files[name]; !ok || flags&os.O_TRUNC != 0 {
		info, err := f.Stat()
		if err != nil {
			f.Close()
			return nil, err
		}
		if info.Size()-a.files[name] > a.limit-a.used {
			f.Close()
			a.full = true
			return nil, ErrLimit
		}
		a.resize(name, info.Size())
	}
	return &File{file: f, area: a, name: name}, nil
}

func (a *Area) Exists(name string) bool {
	a.mu.Lock()
	defer a.mu.Unlock()
	_, ok := a.files[name]
	return ok
}

func (a *Area) Remove(name string) error {
	if !localName(name) {
		return fmt.Errorf("invalid staging file name %q", name)
	}
	a.mu.Lock()
	defer a.mu.Unlock()
	if err := os.Remove(filepath.Join(a.dir, name)); err != nil {
		return err
	}
	a.used -= a.files[name]
	delete(a.files, name)
	return nil
}

func (a *Area) resize(name string, size int64) {
	a.used += size - a.files[name]
	a.files[name] = size
	a.peak = max(a.peak, a.used)
}

func localName(name string) bool {
	return filepath.IsLocal(name) && filepath.Base(name) == name
}

type File struct {
	file *os.File
	area *Area
	name string
	pos  int64
}

func (f *File) Name() string { return f.file.Name() }
func (f *File) Close() error { return f.file.Close() }
func (f *File) Sync() error  { return f.file.Sync() }

func (f *File) Size() (int64, error) {
	info, err := f.file.Stat()
	if err != nil {
		return 0, err
	}
	return info.Size(), nil
}

func (f *File) ReadAt(p []byte, offset int64) (int, error) { return f.file.ReadAt(p, offset) }

func (f *File) Write(p []byte) (int, error) {
	n, err := f.WriteAt(p, f.pos)
	f.pos += int64(n)
	return n, err
}

func (f *File) WriteAt(p []byte, offset int64) (int, error) {
	a := f.area
	a.mu.Lock()
	defer a.mu.Unlock()
	size := a.files[f.name]
	end := offset + int64(len(p))
	if offset < 0 || end < offset || end-size > a.limit-a.used {
		a.full = true
		return 0, ErrLimit
	}
	n, err := f.file.WriteAt(p, offset)
	if n > 0 && offset+int64(n) > size {
		a.resize(f.name, offset+int64(n))
	}
	return n, err
}

func (f *File) Truncate(size int64) error {
	a := f.area
	a.mu.Lock()
	defer a.mu.Unlock()
	if size < 0 || size-a.files[f.name] > a.limit-a.used {
		a.full = true
		return ErrLimit
	}
	if err := f.file.Truncate(size); err != nil {
		return err
	}
	a.resize(f.name, size)
	return nil
}

func (f *File) Remove() error {
	return errors.Join(f.Close(), f.area.Remove(f.name))
}

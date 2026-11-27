package staging

import (
	"bytes"
	"context"
	"crypto/sha256"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"

	"officeroutines/internal/appconfig"
)

// EditOfficeFile makes a working copy on the same filesystem and replaces the
// locked source only once edit has verified its output.
func EditOfficeFile(ctx context.Context, path string, edit func(string) error) error {
	if err := requireClosed(path); err != nil {
		return err
	}
	original, err := os.Lstat(path)
	if err != nil {
		return err
	}
	if !original.Mode().IsRegular() || original.Mode().Perm()&0o222 == 0 {
		return fmt.Errorf("choose a writable regular Office file")
	}
	source, err := openLockedOfficeFile(path)
	if err != nil {
		return err
	}
	defer source.Close()
	info, err := source.Stat()
	if err != nil || !sameSource(original, info) {
		return fmt.Errorf("the source workbook changed before editing")
	}
	stage, err := appconfig.MkdirPrivateTemp(filepath.Dir(path), ".ofrt-edit-")
	if err != nil {
		return err
	}
	defer os.RemoveAll(stage)
	working := filepath.Join(stage, filepath.Base(path))
	target, err := os.OpenFile(working, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o600)
	if err != nil {
		return err
	}
	before := sha256.New()
	_, err = io.CopyN(io.MultiWriter(target, before), source, info.Size())
	if err := errors.Join(err, target.Close()); err != nil {
		return err
	}
	if err := edit(working); err != nil {
		return err
	}
	if err := syncReplacement(working, info.Mode().Perm()); err != nil {
		return err
	}
	if err := preserveReplacementAccess(source, working); err != nil {
		return fmt.Errorf("preserve Office file access permissions: %w", err)
	}
	if _, err := source.Seek(0, io.SeekStart); err != nil {
		return err
	}
	after := sha256.New()
	if _, err := io.Copy(after, source); err != nil {
		return err
	}
	current, err := os.Lstat(path)
	if err != nil || !sameSource(info, current) || !bytes.Equal(before.Sum(nil), after.Sum(nil)) {
		return fmt.Errorf("the source workbook changed during editing")
	}
	if err := requireClosed(path); err != nil {
		return err
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	if err := os.Rename(working, path); err != nil {
		return fmt.Errorf("replace verified Office file: %w", err)
	}
	return nil
}

func sameSource(a, b os.FileInfo) bool {
	return os.SameFile(a, b) && a.Size() == b.Size() && a.Mode() == b.Mode() && a.ModTime().Equal(b.ModTime())
}

func requireClosed(path string) error {
	directory, name := filepath.Split(path)
	names := []string{"~$" + name}
	if strings.EqualFold(filepath.Ext(name), ".docx") && len(name) > 2 {
		names = append(names, "~$"+name[2:])
	}
	for _, owner := range names {
		if _, err := os.Lstat(filepath.Join(directory, owner)); !errors.Is(err, os.ErrNotExist) {
			return fmt.Errorf("close the file in Office before editing the saved copy")
		}
	}
	return nil
}

func syncReplacement(path string, permissions os.FileMode) error {
	file, err := os.OpenFile(path, os.O_RDWR, 0)
	if err != nil {
		return err
	}
	return errors.Join(file.Chmod(permissions), file.Sync(), file.Close())
}

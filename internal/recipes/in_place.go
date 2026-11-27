package recipes

import (
	"bytes"
	"context"
	"crypto/sha256"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"

	"officeroutines/internal/data"
	"officeroutines/internal/officecli"
)

func applyInPlace(ctx context.Context, file string, patch data.LivePatch, receipt Receipt) (Receipt, error) {
	ownerFile := filepath.Join(filepath.Dir(file), "~$"+filepath.Base(file))
	if _, err := os.Lstat(ownerFile); !errors.Is(err, os.ErrNotExist) {
		return receipt, fmt.Errorf("close the workbook in Excel before replaying in place")
	}
	source, err := os.Open(file)
	if err != nil {
		return receipt, err
	}
	defer source.Close()
	if err := lockWorkbook(source); err != nil {
		return receipt, err
	}
	info, err := source.Stat()
	if err != nil {
		return receipt, err
	}
	stage, err := os.MkdirTemp(filepath.Dir(file), ".ofrt-replay-")
	if err != nil {
		return receipt, err
	}
	defer os.RemoveAll(stage)
	working := filepath.Join(stage, "replay.xlsx")
	copy, err := os.OpenFile(working, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o600)
	if err != nil {
		return receipt, err
	}
	before := sha256.New()
	_, err = io.CopyN(io.MultiWriter(copy, before), source, info.Size())
	if err := errors.Join(err, copy.Close()); err != nil {
		return receipt, err
	}
	plan, err := prepareSaved(ctx, working, patch)
	if err != nil {
		return receipt, err
	}
	client := officecli.Client{}
	if err := writeSaved(ctx, &client, working, patch, plan); err != nil {
		return receipt, err
	}
	if err := syncReplacement(working, info.Mode().Perm()); err != nil {
		return receipt, err
	}
	if _, err := source.Seek(0, io.SeekStart); err != nil {
		return receipt, err
	}
	after := sha256.New()
	if _, err := io.Copy(after, source); err != nil {
		return receipt, err
	}
	current, err := os.Lstat(file)
	if err != nil || !os.SameFile(info, current) || !info.ModTime().Equal(current.ModTime()) ||
		info.Mode() != current.Mode() || !bytes.Equal(before.Sum(nil), after.Sum(nil)) {
		return receipt, fmt.Errorf("the source workbook changed during replay")
	}
	if _, err := os.Lstat(ownerFile); !errors.Is(err, os.ErrNotExist) {
		return receipt, fmt.Errorf("the workbook was opened in Excel during replay")
	}
	if err := ctx.Err(); err != nil {
		return receipt, err
	}
	if err := os.Rename(working, file); err != nil {
		return receipt, fmt.Errorf("replace verified workbook: %w", err)
	}
	receipt.Targets = []TargetResult{{Workbook: file, Output: file, Rows: plan.rows, Cells: len(plan.cells)}}
	receipt.OfficeCLICalls = client.Calls
	return receipt, nil
}

func syncReplacement(path string, permissions os.FileMode) error {
	file, err := os.OpenFile(path, os.O_RDWR, 0)
	if err != nil {
		return err
	}
	return errors.Join(file.Chmod(permissions), file.Sync(), file.Close())
}

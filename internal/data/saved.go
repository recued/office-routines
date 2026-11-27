package data

import (
	"context"
	"errors"
	"fmt"
	"io"
	"os"

	"officeroutines/internal/filescope"
)

// CopySaved creates a private working copy and verifies the input version.
func CopySaved(ctx context.Context, input, output string) error {
	input, err := filescope.Source(ctx, input)
	if err != nil {
		return err
	}
	source, info, err := openSource(input)
	if err != nil {
		return err
	}
	defer source.Close()
	target, err := os.OpenFile(output, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o600)
	if err != nil {
		return err
	}
	_, err = io.CopyN(target, source, info.Size())
	if err := errors.Join(err, target.Close()); err != nil {
		return err
	}
	current, err := os.Stat(input)
	if err != nil {
		return err
	}
	if !sameVersion(info, current) {
		return fmt.Errorf("%s changed while making a working copy", input)
	}
	return nil
}

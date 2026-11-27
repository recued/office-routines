//go:build !darwin && !windows

package liveexcel

import (
	"context"
	"fmt"

	"officeroutines/internal/ooxml"
)

func saveInDesktopApp(context.Context, ooxml.App, string) error {
	return fmt.Errorf("desktop Office does not run on this system")
}

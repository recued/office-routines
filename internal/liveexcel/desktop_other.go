//go:build !darwin && !windows

package liveexcel

import "context"

// DesktopLauncher reports whether the companion has a packaged desktop app.
func DesktopLauncher(string) func(context.Context) error { return nil }

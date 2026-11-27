package liveexcel

import (
	"context"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
)

// DesktopLauncher opens the packaged jobs window through Launch Services.
func DesktopLauncher(path string) func(context.Context) error {
	app := filepath.Clean(path)
	if !filepath.IsAbs(app) || !strings.EqualFold(filepath.Ext(app), ".app") {
		return nil
	}
	if info, err := os.Stat(app); err != nil || !info.IsDir() {
		return nil
	}
	return func(ctx context.Context) error {
		command := exec.CommandContext(ctx, "/usr/bin/open", "-a", app, "officeroutines://jobs")
		if output, err := command.CombinedOutput(); err != nil {
			return fmt.Errorf("could not open OfficeRoutines: %w %s", err, strings.TrimSpace(string(output)))
		}
		return nil
	}
}

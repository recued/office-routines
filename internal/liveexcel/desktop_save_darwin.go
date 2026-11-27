package liveexcel

import (
	"context"
	"fmt"
	"os/exec"
	"strings"

	"officeroutines/internal/ooxml"
)

// saveInDesktopApp saves an open PowerPoint deck through PowerPoint itself:
// the PowerPoint JavaScript API has no save.
func saveInDesktopApp(ctx context.Context, app ooxml.App, path string) error {
	if app != ooxml.SlidesApp {
		return fmt.Errorf("only PowerPoint decks are saved through the desktop app")
	}
	quoted := `"` + strings.NewReplacer(`\`, `\\`, `"`, `\"`).Replace(path) + `"`
	script := `tell application "Microsoft PowerPoint" to save (first presentation whose full name is ` + quoted + `)`
	if output, err := exec.CommandContext(ctx, "/usr/bin/osascript", "-e", script).CombinedOutput(); err != nil {
		return fmt.Errorf("PowerPoint did not save the deck: %s", strings.TrimSpace(string(output)))
	}
	return nil
}

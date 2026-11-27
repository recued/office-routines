package liveexcel

import (
	"context"
	"fmt"
	"os"
	"os/exec"
	"strings"

	"officeroutines/internal/ooxml"
)

// saveInDesktopApp saves an open PowerPoint deck through PowerPoint itself:
// the PowerPoint JavaScript API has no save. The path travels in the
// environment, so no quoting reaches the script.
func saveInDesktopApp(ctx context.Context, app ooxml.App, path string) error {
	if app != ooxml.SlidesApp {
		return fmt.Errorf("only PowerPoint decks are saved through the desktop app")
	}
	const script = `$app = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application'); ` +
		`foreach ($deck in $app.Presentations) { if ($deck.FullName -eq $env:OFRT_SAVE_PATH) { $deck.Save(); exit 0 } }; exit 3`
	command := exec.CommandContext(ctx, "powershell.exe", "-NoProfile", "-NonInteractive", "-Command", script)
	command.Env = append(os.Environ(), "OFRT_SAVE_PATH="+path)
	if output, err := command.CombinedOutput(); err != nil {
		return fmt.Errorf("PowerPoint did not save the deck: %s", strings.TrimSpace(string(output)))
	}
	return nil
}

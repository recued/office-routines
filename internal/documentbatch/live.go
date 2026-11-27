package documentbatch

import (
	"fmt"
	"net/url"
	"slices"
	"strings"

	"officeroutines/internal/ooxml"
)

func LiveSelectors(app ooxml.App) []string {
	switch app {
	case ooxml.Excel:
		return []string{"sheet", "table"}
	case ooxml.WordApp:
		return []string{"field"}
	case ooxml.SlidesApp:
		return []string{"shape"}
	}
	return nil
}

func (cmd Command) IsOverview() bool {
	return cmd.Command == "view" || cmd.Command == "query" ||
		cmd.Command == "get" && (cmd.Path == "" || cmd.Path == "/")
}

// ValidateLive uses the app of the connected pane, since an alias need not
// carry a file extension. Do this before sending any part of a batch to Office.
func (request Request) ValidateLive(app ooxml.App) error {
	cells := 0
	textWrites := make(map[string]struct{})
	for i, cmd := range request.Commands {
		if err := cmd.validateOverview(app); err != nil {
			return fmt.Errorf("batch command %d: %w", i+1, err)
		}
		if cmd.IsOverview() {
			continue
		}
		if cmd.Depth != nil && *cmd.Depth != 0 {
			return fmt.Errorf("batch command %d: live get has no depth option", i+1)
		}
		cmd.Depth = nil
		switch app {
		case ooxml.Excel:
			size, err := cmd.liveCells()
			if err != nil {
				return fmt.Errorf("batch command %d: %w", i+1, err)
			}
			if size > MaxCells-cells {
				return fmt.Errorf("live batches may address at most %d cells in total", MaxCells)
			}
			cells += size
		case ooxml.WordApp, ooxml.SlidesApp:
			name, err := cmd.validateNamedText()
			if err != nil {
				return fmt.Errorf("batch command %d: %w", i+1, err)
			}
			if cmd.Command == "set" {
				textWrites[name] = struct{}{}
				if len(textWrites) > ooxml.MaxTextTargets {
					return fmt.Errorf("live batches may change at most %d named text targets", ooxml.MaxTextTargets)
				}
			}
		default:
			return fmt.Errorf("unsupported live Office app %q", app)
		}
	}
	return nil
}

func (cmd Command) validateOverview(app ooxml.App) error {
	switch cmd.Command {
	case "get":
		if cmd.IsOverview() && cmd.Depth != nil && *cmd.Depth != 0 {
			return fmt.Errorf("live get has no depth option")
		}
	case "view":
		if cmd.Path != "" || cmd.Mode != "" && cmd.Mode != "outline" && (app == ooxml.Excel || cmd.Mode != "text") {
			return fmt.Errorf("use live view with mode outline, or text for Word and PowerPoint")
		}
	case "query":
		if cmd.Path != "" {
			return fmt.Errorf("live query accepts a selector")
		}
		kind, name, exact := strings.Cut(cmd.Selector, "[name=")
		if exact && (!strings.HasSuffix(name, "]") || len(name) == 1 || !ooxml.ValidOfficeText(name[:len(name)-1])) {
			return fmt.Errorf("use a type or type[name=Name] selector")
		}
		if !slices.Contains(LiveSelectors(app), kind) {
			return fmt.Errorf("unsupported live selector %q for %s; see officeroutines_help", cmd.Selector, app)
		}
	}
	return nil
}

func (cmd Command) validateNamedText() (string, error) {
	path, ok := strings.CutPrefix(cmd.Path, "/fields/")
	name, err := url.PathUnescape(path)
	if !ok || path == "" || strings.Contains(path, "/") || err != nil ||
		strings.TrimSpace(name) == "" || !ooxml.ValidOfficeText(name) {
		return "", fmt.Errorf("use a named text path such as /fields/Customer%%20Name")
	}
	if cmd.Command == "set" && (len(cmd.Props) != 1 || cmd.Props[0].Name != "text" ||
		cmd.Props[0].Value == nil || !ooxml.ValidOfficeText(*cmd.Props[0].Value)) {
		return "", fmt.Errorf("live %s accepts one single-line text property up to 4096 bytes", cmd.Command)
	}
	return name, nil
}

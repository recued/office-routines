package officecmd

// Routing between the two channels that share these commands.
//
// Office opens one file of a given name at a time, so a file is either open in
// Office or it is not:
//   - open, with its OfficeRoutines pane connected: the commands run there,
//     through Office.js, so the change is on screen and nothing writes under
//     Office;
//   - open without its pane: a read uses the saved copy and says so; a change
//     is refused until the pane is open, because writing the saved file under
//     Office would be lost on Office's next save;
//   - closed: OfficeCLI changes the saved file, unless the caller asked to keep
//     the change on screen only, which opens the file in Office first. Office
//     opens a pane with a file whose package names it, so the file is given
//     that part before it opens.
//
// The caller decides whether a change is saved. Save false keeps it on screen
// in Office for a person to review; a later save makes it durable.

import (
	"context"
	"errors"
	"fmt"
	"path/filepath"
	"regexp"
	"strings"
	"time"

	"officeroutines/internal/officecli"
	"officeroutines/internal/ooxml"
	"officeroutines/internal/staging"
)

// OpenDocument is a document open in Office with its pane connected.
type OpenDocument struct {
	Path string
	App  string
}

// Live is the connected-document channel: the OfficeRoutines companion.
type Live interface {
	// Connected reports the connected document at path.
	Connected(ctx context.Context, path string) (OpenDocument, bool, error)
	// SameName reports a connected document with path's name at another path.
	SameName(ctx context.Context, path string) (string, error)
	// Office applies commands to a connected document as one transaction and
	// saves it when save is true. With no commands it only saves. A non-empty
	// runID has the companion record the outcome under it.
	Office(ctx context.Context, document string, commands []Command, save bool, runID string) (Result, error)
}

// aliasName is the companion's rule for the alias a pane registers.
var aliasName = regexp.MustCompile(`^[a-zA-Z0-9][a-zA-Z0-9_-]{0,47}$`)

// byAlias reports whether file names a connected document by its alias
// rather than a saved file by its path. A document never saved has no path.
func byAlias(file string) bool {
	return !filepath.IsAbs(file) && aliasName.MatchString(file)
}

func noAlias(name string) error {
	return fmt.Errorf("no document open in Office is connected as %q. Name a saved file by its full path, "+
		"or open the document's OfficeRoutines pane with that alias", name)
}

// Opener opens a saved file in its Office app.
type Opener func(ctx context.Context, path string) error

// TaskPanes is a Live that names the add-in its panes come from, so a closed
// file can be made to open with the pane.
type TaskPanes interface {
	TaskPane(ctx context.Context, path string) (ooxml.TaskPane, bool, error)
}

// Channels are the routes a request may take. Live and Open are nil where no
// companion is configured or Office cannot be opened from here.
type Channels struct {
	OfficeCLI *officecli.Client
	Live      Live
	Open      Opener
	// ConnectTimeout bounds the wait for a newly opened document's pane.
	ConnectTimeout time.Duration
}

// Request is one routed call.
type Request struct {
	File     string
	Commands []Command
	// Save false keeps a change on screen in Office without saving it. Absent
	// saves the change.
	Save *bool
	// RunID, when set, names the change in the companion's own record, so its
	// outcome survives a lost reply.
	RunID string
}

// Dispatch runs a request on the channel the file's state calls for.
func Dispatch(ctx context.Context, channels Channels, request Request) (Result, error) {
	if err := Validate(request.Commands); err != nil {
		return Result{}, err
	}
	if len(request.Commands) == 0 {
		return Result{}, fmt.Errorf("send between 1 and %d commands", MaxCommands)
	}
	readOnly := ReadOnly(request.Commands)
	save := request.Save == nil || *request.Save
	if byAlias(request.File) {
		document, ok := connected(ctx, channels, request.File)
		if !ok {
			return Result{}, noAlias(request.File)
		}
		return live(channels.Live.Office(ctx, document.Path, request.Commands, save && !readOnly, request.RunID))
	}
	path, err := savedFile(ctx, request.File)
	if err != nil {
		return Result{}, err
	}
	if document, ok := connected(ctx, channels, path); ok {
		return live(channels.Live.Office(ctx, document.Path, request.Commands, save && !readOnly, request.RunID))
	}
	if _, open := ownerFile(path); open {
		if readOnly {
			result, err := Run(ctx, channels.OfficeCLI, path, request.Commands)
			result.Note = fmt.Sprintf("%s is open in %s, so this read the saved file without any changes made there since it was saved.",
				filepath.Base(path), appName(path))
			return result, err
		}
		return Result{}, fmt.Errorf("%s is open in %s without its OfficeRoutines pane. Open the pane there, or close the file, then try again",
			filepath.Base(path), appName(path))
	}
	if save || readOnly {
		return Run(ctx, channels.OfficeCLI, path, request.Commands)
	}
	document, note, err := openWithPane(ctx, channels, path)
	if err != nil {
		return Result{}, err
	}
	result, err := live(channels.Live.Office(ctx, document.Path, request.Commands, false, request.RunID))
	result.Note = strings.TrimSpace(note + " " + result.Note)
	return result, err
}

// live marks a result, failed or not, as coming from the document open in Office.
func live(result Result, err error) (Result, error) {
	result.Live = true
	return result, err
}

// SaveDocument saves a document open in Office with its pane connected. A
// closed file has no unsaved changes.
func SaveDocument(ctx context.Context, channels Channels, file string) (Result, error) {
	if byAlias(file) {
		document, ok := connected(ctx, channels, file)
		if !ok {
			return Result{}, noAlias(file)
		}
		return live(channels.Live.Office(ctx, document.Path, nil, true, ""))
	}
	path, err := savedFile(ctx, file)
	if err != nil {
		return Result{}, err
	}
	if document, ok := connected(ctx, channels, path); ok {
		return live(channels.Live.Office(ctx, document.Path, nil, true, ""))
	}
	if _, open := ownerFile(path); open {
		return Result{}, fmt.Errorf("%s is open in %s without its OfficeRoutines pane. Save it there, or open the pane and try again",
			filepath.Base(path), appName(path))
	}
	return Result{File: path, Saved: true, Note: fmt.Sprintf("%s is not open in Office, so it has no unsaved changes.", filepath.Base(path))}, nil
}

func connected(ctx context.Context, channels Channels, path string) (OpenDocument, bool) {
	if channels.Live == nil {
		return OpenDocument{}, false
	}
	document, ok, err := channels.Live.Connected(ctx, path)
	return document, err == nil && ok
}

// openWithPane opens a closed file in Office and waits for its pane. The
// note says what it changed in the file so that the pane opens with it.
func openWithPane(ctx context.Context, channels Channels, path string) (OpenDocument, string, error) {
	name := filepath.Base(path)
	if channels.Live == nil || channels.Open == nil {
		return OpenDocument{}, "", fmt.Errorf("keeping a change on screen needs Office and the OfficeRoutines companion on this computer; " +
			"start the MCP server with --excel and the companion connection file, or save the change instead")
	}
	if other, err := channels.Live.SameName(ctx, path); err == nil && other != "" {
		return OpenDocument{}, "", fmt.Errorf("Office already has a file named %s open, from %s. Close it before opening this one", name, filepath.Dir(other))
	}
	note := addTaskPane(ctx, channels, path)
	if err := channels.Open(ctx, path); err != nil {
		return OpenDocument{}, "", fmt.Errorf("open %s in %s: %w", name, appName(path), err)
	}
	timeout := channels.ConnectTimeout
	if timeout <= 0 {
		timeout = 60 * time.Second
	}
	wait, cancel := context.WithTimeout(ctx, timeout)
	defer cancel()
	ticker := time.NewTicker(500 * time.Millisecond)
	defer ticker.Stop()
	for {
		if document, ok := connected(wait, channels, path); ok {
			return document, note, nil
		}
		select {
		case <-wait.Done():
			if errors.Is(ctx.Err(), context.Canceled) {
				return OpenDocument{}, "", ctx.Err()
			}
			return OpenDocument{}, "", fmt.Errorf("opened %s in %s, but its OfficeRoutines pane did not connect within %s. "+
				"Open the pane there, then try again%s", name, appName(path), timeout, strings.TrimSuffix(" ("+note+")", " ()"))
		case <-ticker.C:
		}
	}
}

// addTaskPane gives a closed file the part that makes Office open the
// OfficeRoutines pane with it, through a verified working copy, and says
// what it did. A file it cannot change still opens; its pane then needs
// opening by hand.
func addTaskPane(ctx context.Context, channels Channels, path string) string {
	source, ok := channels.Live.(TaskPanes)
	if !ok {
		return ""
	}
	pane, found, err := source.TaskPane(ctx, path)
	if err != nil || !found {
		return ""
	}
	if opens, err := ooxml.OpensTaskPane(path, pane); err == nil && opens {
		return ""
	}
	added := false
	err = staging.EditOfficeFile(ctx, path, func(working string) error {
		var err error
		added, err = ooxml.AddTaskPane(ctx, working, pane)
		return err
	})
	if err != nil {
		return fmt.Sprintf("OfficeRoutines could not set %s to open with its pane: %v.", filepath.Base(path), err)
	}
	if !added {
		return ""
	}
	return fmt.Sprintf("%s now opens with the OfficeRoutines pane in %s.", filepath.Base(path), appName(path))
}

func appName(path string) string {
	switch strings.ToLower(filepath.Ext(path)) {
	case ".docx":
		return "Word"
	case ".pptx":
		return "PowerPoint"
	default:
		return "Excel"
	}
}

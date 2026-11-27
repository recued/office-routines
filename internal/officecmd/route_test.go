package officecmd

import (
	"context"
	"os"
	"path/filepath"
	"strings"
	"sync"
	"testing"
	"time"

	"officeroutines/internal/officecli"
)

// fakeLive is a companion: the documents whose panes are connected, and the
// calls it received.
type fakeLive struct {
	mu        sync.Mutex
	connected map[string]bool
	sameName  string
	calls     []fakeCall
}

type fakeCall struct {
	document string
	commands int
	save     bool
	runID    string
}

func (f *fakeLive) Connected(_ context.Context, path string) (OpenDocument, bool, error) {
	f.mu.Lock()
	defer f.mu.Unlock()
	return OpenDocument{Path: path, App: "excel"}, f.connected[path], nil
}

func (f *fakeLive) SameName(context.Context, string) (string, error) { return f.sameName, nil }

func (f *fakeLive) Office(_ context.Context, document string, commands []Command, save bool, runID string) (Result, error) {
	f.mu.Lock()
	defer f.mu.Unlock()
	f.calls = append(f.calls, fakeCall{document, len(commands), save, runID})
	return Result{File: document, Live: true, Saved: save, Commands: len(commands)}, nil
}

func (f *fakeLive) connect(path string) {
	f.mu.Lock()
	defer f.mu.Unlock()
	f.connected[path] = true
}

func routeFixture(t *testing.T) (string, *officecli.Client) {
	t.Helper()
	file := filepath.Join(t.TempDir(), "book.xlsx")
	if err := os.WriteFile(file, []byte("x"), 0o600); err != nil {
		t.Fatal(err)
	}
	// An unusable OfficeCLI: a call that reaches it fails and is counted.
	return file, &officecli.Client{Path: filepath.Join(t.TempDir(), "missing-officecli")}
}

var (
	setCell = []Command{{Command: "set", Path: "/Sheet1/A1", Props: []Prop{{Name: "value", Text: text("x")}}}}
	getCell = []Command{{Command: "get", Path: "/Sheet1/A1"}}
	keep    = false
)

func TestAConnectedDocumentIsChangedInOffice(t *testing.T) {
	file, client := routeFixture(t)
	live := &fakeLive{connected: map[string]bool{file: true}}
	channels := Channels{OfficeCLI: client, Live: live}
	if result, err := Dispatch(t.Context(), channels, Request{File: file, Commands: setCell}); err != nil || !result.Live || !result.Saved {
		t.Fatalf("saved live change = %+v, %v", result, err)
	}
	if _, err := Dispatch(t.Context(), channels, Request{File: file, Commands: setCell, Save: &keep, RunID: "edit-2"}); err != nil {
		t.Fatal(err)
	}
	if _, err := Dispatch(t.Context(), channels, Request{File: file, Commands: getCell}); err != nil {
		t.Fatal(err)
	}
	want := []fakeCall{{file, 1, true, ""}, {file, 1, false, "edit-2"}, {file, 1, false, ""}}
	if len(live.calls) != 3 || live.calls[0] != want[0] || live.calls[1] != want[1] || live.calls[2] != want[2] {
		t.Fatalf("companion calls = %+v", live.calls)
	}
	if client.Calls != 0 {
		t.Fatalf("OfficeCLI wrote under Office %d times", client.Calls)
	}
}

func TestAFileOpenWithoutItsPaneIsNotChangedUnderOffice(t *testing.T) {
	file, client := routeFixture(t)
	if err := os.WriteFile(filepath.Join(filepath.Dir(file), "~$book.xlsx"), nil, 0o600); err != nil {
		t.Fatal(err)
	}
	live := &fakeLive{connected: map[string]bool{}}
	_, err := Dispatch(t.Context(), Channels{OfficeCLI: client, Live: live}, Request{File: file, Commands: setCell})
	if err == nil || !strings.Contains(err.Error(), "open in Excel without its OfficeRoutines pane") {
		t.Fatalf("write under Office = %v", err)
	}
	if client.Calls != 0 || len(live.calls) != 0 {
		t.Fatalf("a refused write reached a channel: OfficeCLI %d, companion %d", client.Calls, len(live.calls))
	}
	if _, err := SaveDocument(t.Context(), Channels{OfficeCLI: client, Live: live}, file); err == nil {
		t.Fatal("saved a file open without its pane")
	}
}

func TestOnScreenOnlyOpensAClosedFileWithItsPane(t *testing.T) {
	file, client := routeFixture(t)
	live := &fakeLive{connected: map[string]bool{}}
	opened := 0
	channels := Channels{OfficeCLI: client, Live: live, ConnectTimeout: 3 * time.Second,
		Open: func(_ context.Context, path string) error {
			opened++
			go func() { time.Sleep(600 * time.Millisecond); live.connect(path) }()
			return nil
		}}
	result, err := Dispatch(t.Context(), channels, Request{File: file, Commands: setCell, Save: &keep})
	if err != nil || opened != 1 || !result.Live || result.Saved {
		t.Fatalf("on-screen change = %+v, %v (opened %d)", result, err, opened)
	}
	if client.Calls != 0 {
		t.Fatal("an on-screen change wrote the saved file")
	}
}

func TestOnScreenOnlyRefusesWhatOfficeCannotOpen(t *testing.T) {
	file, client := routeFixture(t)
	opened := 0
	open := func(context.Context, string) error { opened++; return nil }
	for name, channels := range map[string]Channels{
		"no companion":  {OfficeCLI: client, Open: open},
		"no opener":     {OfficeCLI: client, Live: &fakeLive{connected: map[string]bool{}}},
		"same name":     {OfficeCLI: client, Open: open, Live: &fakeLive{connected: map[string]bool{}, sameName: "/elsewhere/book.xlsx"}},
		"pane too slow": {OfficeCLI: client, Open: open, Live: &fakeLive{connected: map[string]bool{}}, ConnectTimeout: 700 * time.Millisecond},
	} {
		if _, err := Dispatch(t.Context(), channels, Request{File: file, Commands: setCell, Save: &keep}); err == nil {
			t.Errorf("%s: kept a change on screen", name)
		}
	}
	if opened != 1 {
		t.Fatalf("Office was opened %d times; only the slow pane's case should open it", opened)
	}
	if client.Calls != 0 {
		t.Fatal("a refused on-screen change wrote the saved file")
	}
}

func TestSaveMakesAnOnScreenChangeDurable(t *testing.T) {
	file, client := routeFixture(t)
	live := &fakeLive{connected: map[string]bool{file: true}}
	result, err := SaveDocument(t.Context(), Channels{OfficeCLI: client, Live: live}, file)
	if err != nil || !result.Saved || len(live.calls) != 1 || live.calls[0].commands != 0 || !live.calls[0].save {
		t.Fatalf("save = %+v, %v, calls %+v", result, err, live.calls)
	}
	closed, err := SaveDocument(t.Context(), Channels{OfficeCLI: client, Live: &fakeLive{connected: map[string]bool{}}}, file)
	if err != nil || !closed.Saved || closed.Note == "" {
		t.Fatalf("saving a closed file = %+v, %v", closed, err)
	}
}

package liveexcel_test

import (
	"context"
	"encoding/json"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"github.com/coder/websocket"
	"github.com/coder/websocket/wsjson"

	"officeroutines/internal/liveexcel"
	"officeroutines/internal/officecmd"
)

// officeWire is a command as the pane receives it.
type officeWire struct {
	Type   string
	ID     string
	Office *struct {
		Commands []officecmd.Command
		Undo     []json.RawMessage
		Commit   []json.RawMessage
	}
}

func receiveOffice(t *testing.T, ctx context.Context, conn *websocket.Conn, kind string) officeWire {
	t.Helper()
	var command officeWire
	if err := wsjson.Read(ctx, conn, &command); err != nil || command.Type != kind || command.ID == "" {
		t.Fatalf("expected %s, got %+v, %v", kind, command, err)
	}
	return command
}

type officeOutcome struct {
	result officecmd.Result
	err    error
}

func TestLiveDocumentCommandsAreOneTransaction(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 8*time.Second)
	defer cancel()
	root := t.TempDir()
	path := put(t, root, "book.xlsx", "local workbook identity")
	service := newCompanion(t, ctx, root)
	pane, ready := service.hello(t, ctx, map[string]any{"protocol": 1, "app": "excel", "document": path, "office_commands": true, "pair_code": service.pair})
	if ready.Type != "ready" {
		t.Fatalf("Excel pane registration = %s, %s", ready.Type, ready.Message)
	}
	client := liveexcel.NewClient(service.path)
	defer client.Close()

	canonical, err := filepath.EvalSymlinks(path)
	if err != nil {
		t.Fatal(err)
	}
	documents, err := client.LiveDocuments(ctx, "")
	if err != nil || len(documents) != 1 || documents[0].File != canonical || documents[0].App != "excel" {
		t.Fatalf("connected documents = %+v, %v", documents, err)
	}
	if _, ok, err := client.Connected(ctx, path); err != nil || !ok {
		t.Fatalf("the connected workbook is not found by path: %v", err)
	}

	value := "Reviewed"
	set := officecmd.Command{Command: "set", Path: "/Sheet1/C4", Props: []officecmd.Prop{{Name: "value", Text: &value}}}
	get := officecmd.Command{Command: "get", Path: "/Sheet1/C4"}
	run := func(commands []officecmd.Command, save bool) chan officeOutcome {
		done := make(chan officeOutcome, 1)
		go func() {
			result, err := client.Office(ctx, path, commands, save, "")
			done <- officeOutcome{result, err}
		}()
		return done
	}

	// 1. Success: the cleanup the pane asks for, then the save the caller asked for.
	outcome := run([]officecmd.Command{set, get}, true)
	applied := receiveOffice(t, ctx, pane, "office")
	if len(applied.Office.Commands) != 2 || applied.Office.Commands[0].Path != "/Sheet1/C4" {
		t.Fatalf("the pane received %+v", applied.Office)
	}
	send(t, ctx, pane, map[string]any{"type": "done", "id": applied.ID, "office": map[string]any{
		"results": []any{map[string]any{"index": 0, "success": true, "output": "Updated /Sheet1/C4"},
			map[string]any{"index": 1, "success": true, "output": map[string]any{"text": "Reviewed"}}},
		"undo":   []any{map[string]any{"restore": "/Sheet1/C4"}},
		"commit": []any{map[string]any{"drop": "backup"}},
	}})
	commit := receiveOffice(t, ctx, pane, "office-commit")
	if len(commit.Office.Commit) != 1 || !strings.Contains(string(commit.Office.Commit[0]), "backup") {
		t.Fatalf("commit = %+v", commit.Office)
	}
	send(t, ctx, pane, map[string]any{"type": "done", "id": commit.ID})
	save := receiveOffice(t, ctx, pane, "office-save")
	send(t, ctx, pane, map[string]any{"type": "done", "id": save.ID})
	if got := <-outcome; got.err != nil || !got.result.Live || !got.result.Saved || len(got.result.Results) != 2 {
		t.Fatalf("saved transaction = %+v, %v", got.result, got.err)
	}

	// 2. A command fails: the companion undoes what was applied, newest first.
	outcome = run([]officecmd.Command{set, set, set}, false)
	applied = receiveOffice(t, ctx, pane, "office")
	send(t, ctx, pane, map[string]any{"type": "done", "id": applied.ID, "office": map[string]any{
		"results": []any{map[string]any{"index": 0, "success": true}, map[string]any{"index": 1, "success": true},
			map[string]any{"index": 2, "success": false, "error": "Sheet not found"}},
		"undo":    []any{map[string]any{"step": 1}, map[string]any{"step": 2}},
		"failed":  2,
		"message": "Sheet not found",
	}})
	undo := receiveOffice(t, ctx, pane, "office-undo")
	if len(undo.Office.Undo) != 2 || !strings.Contains(string(undo.Office.Undo[0]), `"step":2`) || !strings.Contains(string(undo.Office.Undo[1]), `"step":1`) {
		t.Fatalf("undo steps are not newest first: %s", undo.Office.Undo)
	}
	send(t, ctx, pane, map[string]any{"type": "done", "id": undo.ID})
	if got := <-outcome; got.err == nil || !strings.Contains(got.err.Error(), "command 3: Sheet not found (nothing was changed)") ||
		liveexcel.WriteUnconfirmed(got.err) {
		t.Fatalf("rolled-back transaction = %v", got.err)
	}

	// 3. The undo fails too: the outcome is uncertain, and says to check the document.
	outcome = run([]officecmd.Command{set, set}, false)
	applied = receiveOffice(t, ctx, pane, "office")
	send(t, ctx, pane, map[string]any{"type": "done", "id": applied.ID, "office": map[string]any{
		"results": []any{map[string]any{"index": 0, "success": true}, map[string]any{"index": 1, "success": false}},
		"undo":    []any{map[string]any{"step": 1}},
		"failed":  1,
		"message": "Cell is locked",
	}})
	undo = receiveOffice(t, ctx, pane, "office-undo")
	send(t, ctx, pane, map[string]any{"type": "error", "id": undo.ID, "message": "Excel refused the undo"})
	if got := <-outcome; !liveexcel.WriteUnconfirmed(got.err) || !strings.Contains(got.err.Error(), "check the document") {
		t.Fatalf("a failed undo = %v", got.err)
	}

	// 4. A save on its own.
	outcome = run(nil, true)
	save = receiveOffice(t, ctx, pane, "office-save")
	send(t, ctx, pane, map[string]any{"type": "done", "id": save.ID})
	if got := <-outcome; got.err != nil || !got.result.Saved {
		t.Fatalf("save only = %+v, %v", got.result, got.err)
	}
}

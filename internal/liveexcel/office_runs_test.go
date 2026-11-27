package liveexcel_test

import (
	"context"
	"encoding/json"
	"errors"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"github.com/modelcontextprotocol/go-sdk/mcp"

	"officeroutines/internal/documentbatch"
	"officeroutines/internal/filescope"
	"officeroutines/internal/jobmcp"
	"officeroutines/internal/liveexcel"
	"officeroutines/internal/officecmd"
	"officeroutines/internal/recipes"
)

func TestTheCompanionRecordsNamedChanges(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 10*time.Second)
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
	value := "Reviewed"
	set := []officecmd.Command{{Command: "set", Path: "/Sheet1/C4", Props: []officecmd.Prop{{Name: "value", Text: &value}}}}
	change := func(runID string) chan officeOutcome {
		done := make(chan officeOutcome, 1)
		go func() {
			result, err := client.Office(ctx, path, set, false, runID)
			done <- officeOutcome{result, err}
		}()
		return done
	}

	// A refused change is undone, and its step survives the trip to the caller
	// and the companion's record.
	outcome := change("live-1")
	applied := receiveOffice(t, ctx, pane, "office")
	send(t, ctx, pane, map[string]any{"type": "done", "id": applied.ID, "office": map[string]any{
		"results": []any{map[string]any{"index": 0, "success": false, "error": "Cell is locked"}},
		"failed":  0, "message": "Cell is locked"}})
	var undone *officecmd.Undone
	if got := <-outcome; !errors.As(got.err, &undone) || undone.Step != 1 {
		t.Fatalf("a refused change = %v", got.err)
	}
	if recorded, err := client.OfficeRun(ctx, "live-1"); err != nil || recorded.Status != documentbatch.RolledBack ||
		recorded.FailedStep != 1 || recorded.Backend != "live" {
		t.Fatalf("recorded live-1 = %+v, %v", recorded, err)
	}
	// The same run ID is refused before the pane hears of it.
	if _, err := client.Office(ctx, path, set, false, "live-1"); err == nil || !strings.Contains(err.Error(), "already used") {
		t.Fatalf("a repeated run ID = %v", err)
	}

	// The MCP server finds a change it never heard back about in the
	// companion's record.
	outcome = change("live-2")
	applied = receiveOffice(t, ctx, pane, "office")
	send(t, ctx, pane, map[string]any{"type": "done", "id": applied.ID, "office": map[string]any{
		"results": []any{map[string]any{"index": 0, "success": true}}, "undo": []any{map[string]any{"step": 1}}}})
	if got := <-outcome; got.err != nil || !got.result.Live || got.result.Saved {
		t.Fatalf("an on-screen change = %+v, %v", got.result, got.err)
	}
	library, err := recipes.Open(filepath.Join(root, "mcp-recipes"))
	if err != nil {
		t.Fatal(err)
	}
	scope, err := filescope.New(nil)
	if err != nil {
		t.Fatal(err)
	}
	serverTransport, clientTransport := mcp.NewInMemoryTransports()
	server, err := jobmcp.NewServer(nil, service.path, library, scope).Connect(ctx, serverTransport, nil)
	if err != nil {
		t.Fatal(err)
	}
	defer server.Close()
	session, err := mcp.NewClient(&mcp.Implementation{Name: "office-runs-test", Version: "1"}, nil).Connect(ctx, clientTransport, nil)
	if err != nil {
		t.Fatal(err)
	}
	defer session.Close()
	result, err := session.CallTool(ctx, &mcp.CallToolParams{Name: "officeroutines_read_batch_run", Arguments: map[string]any{"run_id": "live-2"}})
	if err != nil || result.IsError {
		t.Fatalf("read live-2 = %+v, %v", result, err)
	}
	encoded, err := json.Marshal(result.StructuredContent)
	if err != nil {
		t.Fatal(err)
	}
	var recorded documentbatch.Receipt
	if err := json.Unmarshal(encoded, &recorded); err != nil || recorded.Status != documentbatch.Verified ||
		recorded.Backend != "live" || recorded.Saved {
		t.Fatalf("recorded live-2 = %s, %v", encoded, err)
	}
}

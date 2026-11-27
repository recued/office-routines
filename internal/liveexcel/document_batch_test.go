package liveexcel_test

import (
	"context"
	"encoding/json"
	"fmt"
	"path/filepath"
	"testing"
	"time"

	"github.com/coder/websocket"
	"github.com/coder/websocket/wsjson"
	"github.com/modelcontextprotocol/go-sdk/mcp"

	"officeroutines/internal/documentbatch"
	"officeroutines/internal/jobmcp"
	"officeroutines/internal/liveexcel"
	"officeroutines/internal/recipes"
)

func TestCompanionPersistsBatchOutcomeAcrossRestart(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 12*time.Second)
	defer cancel()
	root := t.TempDir()
	companion := newCompanion(t, ctx, root)
	pane := companion.connect(t, ctx, "report")
	value := 12.5
	request := documentbatch.Request{File: "report", Backend: "live", RunID: "live-batch",
		Commands: []documentbatch.Command{{Command: "set", Path: "/Sheet1/B2",
			Props: []documentbatch.Property{{Name: "value", Number: &value}}}}}
	library, err := recipes.Open(filepath.Join(root, "mcp-recipes"))
	if err != nil {
		t.Fatal(err)
	}
	serverTransport, clientTransport := mcp.NewInMemoryTransports()
	mcpServer, err := jobmcp.NewServer(nil, companion.path, library, nil).Connect(ctx, serverTransport, nil)
	if err != nil {
		t.Fatal(err)
	}
	defer mcpServer.Close()
	mcpClient, err := mcp.NewClient(&mcp.Implementation{Name: "live-batch-test", Version: "1"}, nil).Connect(ctx, clientTransport, nil)
	if err != nil {
		t.Fatal(err)
	}
	defer mcpClient.Close()
	type reply struct {
		receipt documentbatch.Receipt
		err     error
	}
	dispatch := func() <-chan reply {
		result := make(chan reply, 1)
		go func() {
			response, err := mcpClient.CallTool(ctx, &mcp.CallToolParams{Name: "officeroutines_batch", Arguments: request})
			if err != nil || response == nil || !response.IsError {
				result <- reply{err: fmt.Errorf("expected a structured MCP failure, got %+v and %v", response, err)}
				return
			}
			raw, err := json.Marshal(response.StructuredContent)
			if err != nil {
				result <- reply{err: err}
				return
			}
			var receipt documentbatch.Receipt
			err = json.Unmarshal(raw, &receipt)
			result <- reply{receipt, err}
		}()
		return result
	}
	read := func(pane *websocket.Conn) string {
		t.Helper()
		var message struct {
			Type, ID string
			Batch    documentbatch.Request `json:"document_batch"`
		}
		if err := wsjson.Read(ctx, pane, &message); err != nil || message.Type != "document-batch" ||
			message.Batch.RunID != request.RunID || len(message.Batch.Commands) != len(request.Commands) {
			t.Fatalf("expected one whole batch at the pane, got %+v, %v", message, err)
		}
		return message.ID
	}
	first := dispatch()
	id := read(pane)
	send(t, ctx, pane, map[string]any{
		"type": "done", "id": id,
		"document_outcome": map[string]any{"status": "rolled_back", "failed_step": 1, "message": "Excel rejected the edit"},
	})
	if result := <-first; result.err != nil || result.receipt.Status != documentbatch.RolledBack {
		t.Fatalf("batch did not return the pane's rollback result: %+v", result)
	}
	request.RunID = "lost-pane"
	lost := dispatch()
	read(pane)
	_ = pane.CloseNow()
	if result := <-lost; result.err != nil || result.receipt.Status != documentbatch.Unconfirmed {
		t.Fatalf("lost pane returned %+v", result)
	}
	companion.shutdown()
	restarted := newCompanion(t, ctx, root)
	reopened := liveexcel.NewClient(restarted.path)
	defer reopened.Close()
	for name, status := range map[string]string{"live-batch": documentbatch.RolledBack, "lost-pane": documentbatch.Unconfirmed} {
		receipt, err := reopened.DocumentBatchRun(ctx, name)
		if err != nil || receipt.Status != status || receipt.Finished == nil {
			t.Fatalf("recovered %q: %+v, %v", name, receipt, err)
		}
	}
	receipt, err := reopened.DocumentBatch(ctx, request)
	if err != nil || receipt.Status != documentbatch.Unconfirmed {
		t.Fatalf("duplicate run was dispatched again: %+v, %v", receipt, err)
	}
}

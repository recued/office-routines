package liveexcel_test

import (
	"context"
	"encoding/json"
	"fmt"
	"path/filepath"
	"slices"
	"testing"
	"time"

	"github.com/coder/websocket"
	"github.com/coder/websocket/wsjson"
	"github.com/modelcontextprotocol/go-sdk/mcp"

	"officeroutines/internal/documentbatch"
	"officeroutines/internal/filescope"
	"officeroutines/internal/jobmcp"
	"officeroutines/internal/liveexcel"
	"officeroutines/internal/recipes"
)

func TestMCPDiscoversAndAddressesLiveOfficeDocuments(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 12*time.Second)
	defer cancel()
	root := t.TempDir()
	companion := newCompanion(t, ctx, root)
	file := filepath.Join(root, "Letter.docx")
	letter, ready := companion.hello(t, ctx, map[string]any{
		"protocol": 1, "app": "word", "document": file, "workbook": "letter",
		"document_tools": true, "pair_code": companion.pair,
	})
	if ready.Type != "ready" || ready.Enrollment == "" {
		t.Fatalf("could not connect the Word pane: %s", ready.Message)
	}
	report := filepath.Join(root, "Report.xlsx")
	excel, excelReady := companion.hello(t, ctx, map[string]any{
		"protocol": 1, "document": report, "document_tools": true, "enrollment": ready.Enrollment,
	})
	if excelReady.Type != "ready" {
		t.Fatalf("could not connect the Excel pane: %s", excelReady.Message)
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
	server, err := jobmcp.NewServer(nil, companion.path, library, scope).Connect(ctx, serverTransport, nil)
	if err != nil {
		t.Fatal(err)
	}
	defer server.Close()
	client, err := mcp.NewClient(&mcp.Implementation{Name: "live-documents-test", Version: "1"}, nil).Connect(ctx, clientTransport, nil)
	if err != nil {
		t.Fatal(err)
	}
	defer client.Close()
	call := func(name string, args map[string]any) (*mcp.CallToolResult, error) {
		return client.CallTool(ctx, &mcp.CallToolParams{Name: "officeroutines_" + name, Arguments: args})
	}
	check := func(result *mcp.CallToolResult, err error, wantError bool) []byte {
		t.Helper()
		if err != nil || result == nil || result.IsError != wantError {
			t.Fatalf("unexpected MCP reply: %+v, %v", result, err)
		}
		body, err := json.Marshal(result.StructuredContent)
		if err != nil {
			t.Fatal(err)
		}
		return body
	}
	result, err := call("help", map[string]any{"backend": "live"})
	var help struct {
		Documents []liveexcel.LiveDocument `json:"documents"`
	}
	if err := json.Unmarshal(check(result, err, false), &help); err != nil || len(help.Documents) != 2 {
		t.Fatalf("live discovery: %+v, %v", help, err)
	}
	if word, book := help.Documents[0], help.Documents[1]; word.File != file || word.Alias != "letter" ||
		!slices.Contains(word.Commands, "set") || word.Property != "text" ||
		book.File != report || !slices.Contains(book.Commands, "view") || slices.Contains(book.Commands, "set") {
		t.Fatalf("discovery did not reflect app and host capabilities: %+v", help.Documents)
	}
	result, err = call("get", map[string]any{"backend": "live", "file": "letter", "path": "/Sheet1/A1"})
	check(result, err, true)
	result, err = call("get", map[string]any{"backend": "live", "file": report, "path": "/Sheet1/A1"})
	check(result, err, true)

	exchange := func(pane *websocket.Conn, name string, args map[string]any, command documentbatch.Command, outcome documentbatch.Outcome) []byte {
		t.Helper()
		type reply struct {
			result *mcp.CallToolResult
			err    error
		}
		done := make(chan reply, 1)
		go func() {
			result, err := call(name, args)
			done <- reply{result, err}
		}()
		var message struct {
			Type, ID string
			Batch    documentbatch.Request `json:"document_batch"`
		}
		if err := wsjson.Read(ctx, pane, &message); err != nil || message.Type != "document-batch" ||
			len(message.Batch.Commands) != 1 || message.Batch.Commands[0].Command != command.Command ||
			message.Batch.Commands[0].Path != command.Path {
			t.Fatalf("unexpected command at %s: %+v, %v", name, message, err)
		}
		send(t, ctx, pane, map[string]any{"type": "done", "id": message.ID, "document_outcome": outcome})
		response := <-done
		return check(response.result, response.err, outcome.Status != documentbatch.Verified)
	}
	raw := exchange(excel, "view", map[string]any{"backend": "live", "file": report},
		documentbatch.Command{Command: "view"}, documentbatch.Outcome{Status: documentbatch.Verified,
			Results: []json.RawMessage{json.RawMessage(`{"app":"excel","sheets":[{"name":"Sheet1"}]}`)}})
	var view struct {
		Result struct {
			Sheets []struct{ Name string }
		}
	}
	if err := json.Unmarshal(raw, &view); err != nil || len(view.Result.Sheets) != 1 || view.Result.Sheets[0].Name != "Sheet1" {
		t.Fatalf("live view reply: %s, %v", raw, err)
	}
	set := map[string]any{"backend": "live", "file": "letter", "path": "/fields/Customer%20Name", "run_id": "named-write",
		"props": []map[string]any{{"name": "text", "value": "North"}}}
	raw = exchange(letter, "set", set, documentbatch.Command{Command: "set", Path: "/fields/Customer%20Name"},
		documentbatch.Outcome{Status: documentbatch.RolledBack, FailedStep: 1, Message: "Word rejected the write"})
	var receipt documentbatch.Receipt
	if err := json.Unmarshal(raw, &receipt); err != nil || receipt.Status != documentbatch.RolledBack || receipt.RunID != "named-write" {
		t.Fatalf("live set receipt: %s, %v", raw, err)
	}
	result, err = call("set", set)
	if err := json.Unmarshal(check(result, err, true), &receipt); err != nil || receipt.Status != documentbatch.RolledBack {
		t.Fatalf("duplicate run replayed the edit: %+v, %v", receipt, err)
	}
}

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

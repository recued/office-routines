package jobmcp

import (
	"bytes"
	"context"
	"encoding/json"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/modelcontextprotocol/go-sdk/mcp"

	"officeroutines/internal/filescope"
	"officeroutines/internal/officecli"
	"officeroutines/internal/recipes"
)

func commandSession(t *testing.T, ctx context.Context, folders ...string) *mcp.ClientSession {
	t.Helper()
	if _, err := officecli.Resolve(); err != nil {
		t.Skipf("OfficeCLI unavailable: %v", err)
	}
	library, err := recipes.Open(filepath.Join(t.TempDir(), "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	var scope *filescope.Scope
	if folders != nil {
		if scope, err = filescope.New(folders); err != nil {
			t.Fatal(err)
		}
	}
	return connectTestClient(t, ctx, library, scope)
}

// callCommand calls a tool and returns its structured result, or the error
// text it reported.
func callCommand(t *testing.T, ctx context.Context, session *mcp.ClientSession, tool string, arguments map[string]any) (map[string]any, string) {
	t.Helper()
	result, err := session.CallTool(ctx, &mcp.CallToolParams{Name: tool, Arguments: arguments})
	if err != nil {
		t.Fatalf("%s: %v", tool, err)
	}
	if result.IsError {
		var message strings.Builder
		for _, content := range result.Content {
			if text, ok := content.(*mcp.TextContent); ok {
				message.WriteString(text.Text)
			}
		}
		return nil, message.String()
	}
	encoded, err := json.Marshal(result.StructuredContent)
	if err != nil {
		t.Fatal(err)
	}
	var structured map[string]any
	if err := json.Unmarshal(encoded, &structured); err != nil {
		t.Fatal(err)
	}
	return structured, ""
}

func mustCall(t *testing.T, ctx context.Context, session *mcp.ClientSession, tool string, arguments map[string]any) map[string]any {
	t.Helper()
	result, failure := callCommand(t, ctx, session, tool, arguments)
	if failure != "" {
		t.Fatalf("%s %v: %s", tool, arguments, failure)
	}
	return result
}

func TestDocumentCommandsEditEachOfficeFormatInPlace(t *testing.T) {
	ctx := t.Context()
	root := t.TempDir()
	session := commandSession(t, ctx, root)

	book := filepath.Join(root, "sales.xlsx")
	if created := mustCall(t, ctx, session, createTool, map[string]any{"file": book}); created["created"] != true {
		t.Fatalf("create = %v", created)
	}
	edited := mustCall(t, ctx, session, batchTool, map[string]any{"file": book, "commands": []any{
		map[string]any{"command": "set", "path": "/Sheet1/A1", "props": []any{map[string]any{"name": "value", "value": "Branch"}}},
		map[string]any{"command": "set", "path": "/Sheet1/B1", "props": []any{map[string]any{"name": "value", "number": 125}}},
		map[string]any{"command": "set", "path": "/Sheet1/C1", "props": []any{map[string]any{"name": "formula", "value": "B1*2"}}},
	}})
	if edited["saved"] != true || edited["commands"] != float64(3) {
		t.Fatalf("batch = %v", edited)
	}
	// A new server process reads the saved file, not an in-memory resident.
	reader := commandSession(t, ctx, root)
	read := mustCall(t, ctx, reader, getTool, map[string]any{"file": book, "path": "/Sheet1/A1:C1"})
	if text := mustJSON(t, read); !strings.Contains(text, `"Branch"`) || !strings.Contains(text, "125") || !strings.Contains(text, "B1*2") {
		t.Fatalf("read back %s", text)
	}

	document := filepath.Join(root, "notes.docx")
	mustCall(t, ctx, session, createTool, map[string]any{"file": document})
	mustCall(t, ctx, session, addTool, map[string]any{"file": document, "parent": "/body", "type": "paragraph",
		"props": []any{map[string]any{"name": "text", "value": "Second"}}})
	mustCall(t, ctx, session, addTool, map[string]any{"file": document, "parent": "/body", "type": "paragraph", "index": 0,
		"props": []any{map[string]any{"name": "text", "value": "First"}}})
	found := mustCall(t, ctx, session, queryTool, map[string]any{"file": document, "selector": "paragraph"})
	if text := mustJSON(t, found); strings.Index(text, "First") > strings.Index(text, "Second") || !strings.Contains(text, "Second") {
		t.Fatalf("paragraphs out of order: %s", text)
	}
	mustCall(t, ctx, session, removeTool, map[string]any{"file": document, "path": "/body/p[1]"})
	view := mustCall(t, ctx, session, viewTool, map[string]any{"file": document, "mode": "text"})
	if text := mustJSON(t, view); strings.Contains(text, "First") || !strings.Contains(text, "Second") {
		t.Fatalf("after removing the first paragraph: %s", text)
	}

	deck := filepath.Join(root, "review.pptx")
	mustCall(t, ctx, session, createTool, map[string]any{"file": deck})
	mustCall(t, ctx, session, batchTool, map[string]any{"file": deck, "commands": []any{
		map[string]any{"command": "add", "parent": "/", "type": "slide"},
		map[string]any{"command": "add", "parent": "/", "type": "slide"},
		map[string]any{"command": "add", "parent": "/slide[2]", "type": "shape", "props": []any{map[string]any{"name": "text", "value": "Totals"}}},
		map[string]any{"command": "swap", "path": "/slide[1]", "path2": "/slide[2]"},
	}})
	shape := mustCall(t, ctx, session, getTool, map[string]any{"file": deck, "path": "/slide[1]/shape[1]"})
	if text := mustJSON(t, shape); !strings.Contains(text, "Totals") {
		t.Fatalf("swapped slide 1 = %s", text)
	}
	help := mustCall(t, ctx, session, helpTool, map[string]any{"format": "xlsx", "element": "cell"})
	if reference := mustJSON(t, help["reference"]); !strings.Contains(reference, "/Sheet1/A1") || !strings.Contains(reference, `"set":true`) {
		t.Fatalf("help = %.300s", reference)
	}
}

func TestAFailedCommandLeavesTheFileUnchanged(t *testing.T) {
	ctx := t.Context()
	root := t.TempDir()
	session := commandSession(t, ctx, root)
	book := filepath.Join(root, "book.xlsx")
	mustCall(t, ctx, session, createTool, map[string]any{"file": book})
	mustCall(t, ctx, session, setTool, map[string]any{"file": book, "path": "/Sheet1/A1",
		"props": []any{map[string]any{"name": "value", "value": "Keep"}}})
	before, err := os.ReadFile(book)
	if err != nil {
		t.Fatal(err)
	}
	_, failure := callCommand(t, ctx, session, batchTool, map[string]any{"file": book, "commands": []any{
		map[string]any{"command": "remove", "path": "/Sheet1/A1"},
		map[string]any{"command": "set", "path": "/NoSuchSheet/A1", "props": []any{map[string]any{"name": "value", "value": "x"}}},
	}})
	if !strings.Contains(failure, "command 2") || !strings.Contains(failure, "nothing was saved") {
		t.Fatalf("failure = %q", failure)
	}
	after, err := os.ReadFile(book)
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Equal(before, after) {
		t.Fatal("a refused batch changed the file")
	}
}

func TestDocumentCommandsStayInTheAllowedFolders(t *testing.T) {
	ctx := t.Context()
	allowed, outside := t.TempDir(), t.TempDir()
	session := commandSession(t, ctx, allowed)
	if _, failure := callCommand(t, ctx, session, createTool, map[string]any{"file": filepath.Join(outside, "x.xlsx")}); failure == "" {
		t.Fatal("created a file outside the allowed folders")
	}
	book := filepath.Join(allowed, "book.xlsx")
	mustCall(t, ctx, session, createTool, map[string]any{"file": book})
	secret := filepath.Join(outside, "secret.png")
	if err := os.WriteFile(secret, []byte("not a picture"), 0o600); err != nil {
		t.Fatal(err)
	}
	if _, failure := callCommand(t, ctx, session, addTool, map[string]any{"file": book, "parent": "/Sheet1", "type": "picture",
		"props": []any{map[string]any{"name": "src", "value": secret}}}); !strings.Contains(failure, "outside") {
		t.Fatalf("a picture from outside the allowed folders: %q", failure)
	}
	if _, failure := callCommand(t, ctx, session, getTool, map[string]any{"file": filepath.Join(outside, "book.xlsx")}); failure == "" {
		t.Fatal("read a file outside the allowed folders")
	}
	if err := os.WriteFile(filepath.Join(allowed, "~$book.xlsx"), nil, 0o600); err != nil {
		t.Fatal(err)
	}
	if _, failure := callCommand(t, ctx, session, setTool, map[string]any{"file": book, "path": "/Sheet1/A1",
		"props": []any{map[string]any{"name": "value", "value": "x"}}}); !strings.Contains(failure, "open in Excel without its OfficeRoutines pane") {
		t.Fatalf("a write while Excel holds the file: %q", failure)
	}
	mustCall(t, ctx, session, getTool, map[string]any{"file": book, "path": "/Sheet1/A1"})
}

func TestCellValuesKeepTheTypeTheCallerGave(t *testing.T) {
	ctx := t.Context()
	root := t.TempDir()
	session := commandSession(t, ctx, root)
	book := filepath.Join(root, "codes.xlsx")
	mustCall(t, ctx, session, createTool, map[string]any{"file": book})
	edited := mustCall(t, ctx, session, batchTool, map[string]any{"file": book, "commands": []any{
		// OfficeCLI would read these texts as a number and a date.
		map[string]any{"command": "set", "path": "/Sheet1/A1", "props": []any{map[string]any{"name": "value", "value": "123"}}},
		map[string]any{"command": "set", "path": "/Sheet1/B1", "props": []any{map[string]any{"name": "value", "value": "2026-01-05"}}},
		map[string]any{"command": "set", "path": "/Sheet1/C1", "props": []any{map[string]any{"name": "value", "number": 7}}},
		map[string]any{"command": "set", "path": "/Sheet1/D1", "props": []any{map[string]any{"name": "value", "value": "gone"}}},
		map[string]any{"command": "view", "mode": "outline"},
	}})
	// The outline names the file, not the copy OfficeCLI saved through.
	if text := mustJSON(t, edited); !strings.Contains(text, `File: codes.xlsx`) || strings.Contains(text, ".batch-") {
		t.Fatalf("outline of a saved batch = %s", text)
	}
	// Empty text empties the cell.
	mustCall(t, ctx, session, setTool, map[string]any{"file": book, "path": "/Sheet1/D1",
		"props": []any{map[string]any{"name": "value", "value": ""}}})
	found := cells(mustCall(t, ctx, session, getTool, map[string]any{"file": book, "path": "/Sheet1/A1:D1", "depth": 1}))
	if found["/Sheet1/A1"] != [2]string{"123", "String"} || found["/Sheet1/B1"] != [2]string{"2026-01-05", "String"} ||
		found["/Sheet1/C1"] != [2]string{"7", "Number"} || found["/Sheet1/D1"][0] != "" {
		t.Fatalf("typed cells = %v", found)
	}
}

func TestReadsLeaveTheSavedFileAsItWas(t *testing.T) {
	ctx := t.Context()
	root := t.TempDir()
	session := commandSession(t, ctx, root)
	book := filepath.Join(root, "book.xlsx")
	mustCall(t, ctx, session, createTool, map[string]any{"file": book})
	mustCall(t, ctx, session, setTool, map[string]any{"file": book, "path": "/Sheet1/A1",
		"props": []any{map[string]any{"name": "value", "value": "Keep"}}})
	if err := os.Chmod(book, 0o400); err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = os.Chmod(book, 0o600) })
	before, err := os.ReadFile(book)
	if err != nil {
		t.Fatal(err)
	}
	info, err := os.Stat(book)
	if err != nil {
		t.Fatal(err)
	}
	outline := mustJSON(t, mustCall(t, ctx, session, viewTool, map[string]any{"file": book, "mode": "outline"}))
	if !strings.Contains(outline, "File: book.xlsx") || strings.Contains(outline, ".ofrt-") {
		t.Fatalf("outline of a read = %s", outline)
	}
	if found := cells(mustCall(t, ctx, session, getTool, map[string]any{"file": book, "path": "/Sheet1/A1"})); found["/Sheet1/A1"][0] != "Keep" {
		t.Fatalf("read = %v", found)
	}
	// A file that cannot be replaced is refused before OfficeCLI starts.
	if _, failure := callCommand(t, ctx, session, setTool, map[string]any{"file": book, "path": "/Sheet1/A1",
		"props": []any{map[string]any{"name": "value", "value": "x"}}}); !strings.Contains(failure, "writable") {
		t.Fatalf("a write to a read-only file: %q", failure)
	}
	after, err := os.ReadFile(book)
	if err != nil {
		t.Fatal(err)
	}
	latest, err := os.Stat(book)
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Equal(before, after) || !latest.ModTime().Equal(info.ModTime()) {
		t.Fatal("reading the file changed it")
	}
}

func TestARunIDAppliesAChangeOnce(t *testing.T) {
	ctx := t.Context()
	root := t.TempDir()
	session := commandSession(t, ctx, root)
	book := filepath.Join(root, "book.xlsx")
	mustCall(t, ctx, session, createTool, map[string]any{"file": book})
	first := map[string]any{"file": book, "path": "/Sheet1/A1", "run_id": "edit-1",
		"props": []any{map[string]any{"name": "value", "value": "First"}}}
	if done := mustCall(t, ctx, session, setTool, first); done["status"] != "verified" || done["run_id"] != "edit-1" {
		t.Fatalf("first change = %v", done)
	}
	mustCall(t, ctx, session, setTool, map[string]any{"file": book, "path": "/Sheet1/A1",
		"props": []any{map[string]any{"name": "value", "value": "Other"}}})
	// The repeat returns the recorded outcome and leaves the later edit alone.
	if again := mustCall(t, ctx, session, setTool, first); again["status"] != "verified" || again["results"] != nil {
		t.Fatalf("repeated change = %v", again)
	}
	if found := cells(mustCall(t, ctx, session, getTool, map[string]any{"file": book, "path": "/Sheet1/A1"})); found["/Sheet1/A1"][0] != "Other" {
		t.Fatalf("the repeated run ID applied the change again: %v", found)
	}
	other := map[string]any{"file": book, "path": "/Sheet1/A1", "run_id": "edit-1",
		"props": []any{map[string]any{"name": "value", "value": "Third"}}}
	if _, failure := callCommand(t, ctx, session, setTool, other); !strings.Contains(failure, "different batch") {
		t.Fatalf("a run ID reused for another change: %q", failure)
	}

	_, failure := callCommand(t, ctx, session, batchTool, map[string]any{"file": book, "run_id": "edit-2", "commands": []any{
		map[string]any{"command": "set", "path": "/Sheet1/B1", "props": []any{map[string]any{"name": "value", "value": "x"}}},
		map[string]any{"command": "set", "path": "/NoSuchSheet/A1", "props": []any{map[string]any{"name": "value", "value": "x"}}},
	}})
	var refused map[string]any
	if err := json.Unmarshal([]byte(failure), &refused); err != nil || refused["status"] != "rolled_back" || refused["failed_step"] != float64(2) {
		t.Fatalf("a refused batch = %q, %v", failure, err)
	}
	canonical, err := filepath.EvalSymlinks(book)
	if err != nil {
		t.Fatal(err)
	}
	if recorded := mustCall(t, ctx, session, runTool, map[string]any{"run_id": "edit-1"}); recorded["status"] != "verified" ||
		recorded["backend"] != "saved" || recorded["saved"] != true || recorded["file"] != canonical {
		t.Fatalf("recorded edit-1 = %v", recorded)
	}
	if recorded := mustCall(t, ctx, session, runTool, map[string]any{"run_id": "edit-2"}); recorded["status"] != "rolled_back" || recorded["failed_step"] != float64(2) {
		t.Fatalf("recorded edit-2 = %v", recorded)
	}
	if _, failure := callCommand(t, ctx, session, runTool, map[string]any{"run_id": "never"}); !strings.Contains(failure, "no change with run ID") {
		t.Fatalf("an unknown run ID: %q", failure)
	}
}

// cells collects the cells in a get result as path -> {text, type}.
func cells(result map[string]any) map[string][2]string {
	found := map[string][2]string{}
	var walk func(any)
	walk = func(node any) {
		switch value := node.(type) {
		case map[string]any:
			if value["type"] == "cell" {
				path, _ := value["path"].(string)
				text, _ := value["text"].(string)
				format, _ := value["format"].(map[string]any)
				kind, _ := format["type"].(string)
				found[path] = [2]string{text, kind}
			}
			for _, child := range value {
				walk(child)
			}
		case []any:
			for _, child := range value {
				walk(child)
			}
		}
	}
	walk(result)
	return found
}

func mustJSON(t *testing.T, value any) string {
	t.Helper()
	encoded, err := json.Marshal(value)
	if err != nil {
		t.Fatal(err)
	}
	return string(encoded)
}

func TestACopyStaysInTheAllowedFoldersAndKeepsTheSavedFile(t *testing.T) {
	ctx := t.Context()
	root, outside := t.TempDir(), t.TempDir()
	session := commandSession(t, ctx, root)
	book := filepath.Join(root, "book.xlsx")
	mustCall(t, ctx, session, createTool, map[string]any{"file": book})
	mustCall(t, ctx, session, setTool, map[string]any{"file": book, "path": "/Sheet1/A1",
		"props": []any{map[string]any{"name": "value", "value": "Copied"}}})
	copied := filepath.Join(root, "copy.xlsx")
	result := mustJSON(t, mustCall(t, ctx, session, copyTool, map[string]any{"file": book, "to": copied}))
	if !strings.Contains(result, `"format":"document"`) || strings.Contains(result, `"live":true`) {
		t.Fatalf("copy = %s", result)
	}
	if found := cells(mustCall(t, ctx, session, getTool, map[string]any{"file": copied, "path": "/Sheet1/A1"})); found["/Sheet1/A1"][0] != "Copied" {
		t.Fatalf("the copy reads %v", found)
	}
	for name, arguments := range map[string]map[string]any{
		"outside the allowed folders": {"file": book, "to": filepath.Join(outside, "copy.xlsx")},
		"over an existing file":       {"file": book, "to": copied},
		"a PDF with no Office":        {"file": book, "to": filepath.Join(root, "book.pdf")},
	} {
		if _, failure := callCommand(t, ctx, session, copyTool, arguments); failure == "" {
			t.Errorf("%s: copied", name)
		}
	}
	if entries, _ := os.ReadDir(outside); len(entries) != 0 {
		t.Fatal("a refused copy wrote outside the allowed folders")
	}
}

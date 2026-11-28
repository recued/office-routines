package liveexcel_test

import (
	"context"
	"encoding/json"
	"path/filepath"
	"slices"
	"strings"
	"testing"
	"time"

	"github.com/modelcontextprotocol/go-sdk/mcp"

	"officeroutines/internal/filescope"
	"officeroutines/internal/jobmcp"
	"officeroutines/internal/liveexcel"
	"officeroutines/internal/officecli"
	"officeroutines/internal/recipes"
)

func TestOpenDocumentsAreListedAndNamedByAlias(t *testing.T) {
	// help reads its command reference from OfficeCLI.
	if _, err := officecli.Resolve(); err != nil {
		t.Skipf("OfficeCLI unavailable: %v", err)
	}
	ctx, cancel := context.WithTimeout(t.Context(), 10*time.Second)
	defer cancel()
	root := t.TempDir()
	service := newCompanion(t, ctx, root)
	letter := filepath.Join(root, "Letter.docx")
	word, ready := service.hello(t, ctx, map[string]any{"protocol": 1, "app": "word", "document": letter, "workbook": "letter",
		"office_commands": true, "pair_code": service.pair})
	if ready.Type != "ready" || ready.Enrollment == "" {
		t.Fatalf("Word pane registration = %s, %s", ready.Type, ready.Message)
	}
	report := put(t, root, "Report.xlsx", "local workbook identity")
	// A pane from before document commands does not announce them.
	if _, older := service.hello(t, ctx, map[string]any{"protocol": 1, "document": report, "enrollment": ready.Enrollment}); older.Type != "ready" {
		t.Fatalf("Excel pane registration = %s, %s", older.Type, older.Message)
	}
	// A PowerPoint that copies slides can undo a removal, so its listing has no note refusing them.
	deck := filepath.Join(root, "Deck.pptx")
	if _, slides := service.hello(t, ctx, map[string]any{"protocol": 1, "app": "powerpoint", "document": deck,
		"enrollment": ready.Enrollment, "office_commands": true, "slide_copies": true}); slides.Type != "ready" {
		t.Fatalf("PowerPoint pane registration = %s, %s", slides.Type, slides.Message)
	}

	library, err := recipes.Open(filepath.Join(root, "mcp-recipes"))
	if err != nil {
		t.Fatal(err)
	}
	scope, err := filescope.New([]string{root})
	if err != nil {
		t.Fatal(err)
	}
	serverTransport, clientTransport := mcp.NewInMemoryTransports()
	server, err := jobmcp.NewServer(nil, service.path, library, scope).Connect(ctx, serverTransport, nil)
	if err != nil {
		t.Fatal(err)
	}
	defer server.Close()
	session, err := mcp.NewClient(&mcp.Implementation{Name: "office-documents-test", Version: "1"}, nil).Connect(ctx, clientTransport, nil)
	if err != nil {
		t.Fatal(err)
	}
	defer session.Close()
	call := func(name string, arguments map[string]any) (*mcp.CallToolResult, string) {
		t.Helper()
		result, err := session.CallTool(ctx, &mcp.CallToolParams{Name: "officeroutines_" + name, Arguments: arguments})
		if err != nil {
			t.Fatalf("%s: %v", name, err)
		}
		var text strings.Builder
		for _, content := range result.Content {
			if body, ok := content.(*mcp.TextContent); ok {
				text.WriteString(body.Text)
			}
		}
		return result, text.String()
	}

	// Help lists each open document with what its pane can do there.
	result, body := call("help", map[string]any{})
	var help struct {
		Documents []liveexcel.LiveDocument `json:"documents"`
	}
	if err := json.Unmarshal([]byte(body), &help); err != nil || result.IsError || len(help.Documents) != 3 {
		t.Fatalf("help = %s, %v", body, err)
	}
	byApp := map[string]liveexcel.LiveDocument{}
	for _, document := range help.Documents {
		byApp[string(document.App)] = document
	}
	words, book, slides := byApp["word"], byApp["excel"], byApp["powerpoint"]
	if !slices.Contains(slides.Commands, "remove") || strings.Contains(slides.Note, "PowerPointApi 1.8") {
		t.Fatalf("the PowerPoint document's listing = %+v", slides)
	}
	if words.Alias != "letter" || words.App != "word" || !slices.Contains(words.Commands, "set") ||
		!slices.Contains(words.Properties, "text") || !slices.Contains(words.Paths, "/fields/Customer%20Name") {
		t.Fatalf("the Word document's listing = %+v", words)
	}
	if len(book.Commands) != 0 || !strings.Contains(book.Note, "open it again") {
		t.Fatalf("an older pane's listing = %+v", book)
	}

	// The alias reaches the document without naming a file.
	done := make(chan string, 1)
	go func() {
		_, body := call("get", map[string]any{"file": "letter", "path": "/body/p[1]"})
		done <- body
	}()
	frame := receiveOffice(t, ctx, word, "office")
	if len(frame.Office.Commands) != 1 || frame.Office.Commands[0].Path != "/body/p[1]" {
		t.Fatalf("the pane received %+v", frame.Office)
	}
	send(t, ctx, word, map[string]any{"type": "done", "id": frame.ID, "office": map[string]any{
		"results": []any{map[string]any{"index": 0, "success": true, "output": map[string]any{"text": "Dear North"}}}}})
	if body := <-done; !strings.Contains(body, `"live":true`) || !strings.Contains(body, "Dear North") {
		t.Fatalf("read by alias = %s", body)
	}

	// The older pane is not sent commands it cannot run.
	if result, body := call("set", map[string]any{"file": report, "path": "/Sheet1/A1",
		"props": []any{map[string]any{"name": "value", "value": "x"}}}); !result.IsError || !strings.Contains(body, "older version") {
		t.Fatalf("a change through an older pane = %s", body)
	}
	if result, body := call("get", map[string]any{"file": "nobody"}); !result.IsError || !strings.Contains(body, "no document open in Office is connected as") {
		t.Fatalf("an unknown alias = %s", body)
	}
}

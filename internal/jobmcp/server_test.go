package jobmcp

import (
	"bytes"
	"context"
	"encoding/json"
	"fmt"
	"os"
	"path/filepath"
	"reflect"
	"slices"
	"strings"
	"testing"
	"time"

	"github.com/modelcontextprotocol/go-sdk/mcp"

	"officeroutines/internal/data"
	"officeroutines/internal/filescope"
	"officeroutines/internal/recipes"
)

func TestToolDiscovery(t *testing.T) {
	ctx, cancel := context.WithTimeout(context.Background(), 5*time.Second)
	defer cancel()
	root := t.TempDir()
	library, err := recipes.Open(root)
	if err != nil {
		t.Fatal(err)
	}
	session := connectTestClient(t, ctx, library, nil)
	if name := session.InitializeResult().ServerInfo.Name; name != "officeroutines" {
		t.Fatalf("MCP server name: %s", name)
	}
	tools, err := session.ListTools(ctx, nil)
	if err != nil {
		t.Fatal(err)
	}
	var names []string
	for _, tool := range tools.Tools {
		names = append(names, tool.Name)
	}
	slices.Sort(names)
	expected := []string{applyRecipeTool, listRecipesTool, readRecipeTool, readRecipeRunTool, runJobTool, writeTotalTool, selectExcelTool,
		getTool, queryTool, viewTool, setTool, addTool, removeTool, moveTool, batchTool, createTool, helpTool, saveTool, copyTool, runTool}
	slices.Sort(expected)
	if !slices.Equal(names, expected) {
		t.Fatalf("discovered tools: %v", names)
	}
}

// The TypeScript MCP SDK, which OpenClaw uses, refuses a server's whole tool
// list when a property's schema is a bare true or false.
func TestEveryPropertySchemaIsAnObject(t *testing.T) {
	ctx, cancel := context.WithTimeout(context.Background(), 5*time.Second)
	defer cancel()
	library, err := recipes.Open(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	tools, err := connectTestClient(t, ctx, library, nil).ListTools(ctx, nil)
	if err != nil {
		t.Fatal(err)
	}
	var walk func(schema any, path string)
	walk = func(schema any, path string) {
		object, ok := schema.(map[string]any)
		if !ok {
			return
		}
		if properties, ok := object["properties"].(map[string]any); ok {
			for name, property := range properties {
				if _, ok := property.(map[string]any); !ok {
					t.Errorf("%s.properties.%s = %v", path, name, property)
				}
				walk(property, path+".properties."+name)
			}
		}
		walk(object["items"], path+".items")
		walk(object["additionalProperties"], path+".additionalProperties")
		for _, key := range []string{"anyOf", "oneOf", "allOf"} {
			choices, _ := object[key].([]any)
			for i, choice := range choices {
				walk(choice, fmt.Sprintf("%s.%s[%d]", path, key, i))
			}
		}
	}
	for _, tool := range tools.Tools {
		for kind, schema := range map[string]any{"input": tool.InputSchema, "output": tool.OutputSchema} {
			data, err := json.Marshal(schema)
			if err != nil {
				t.Fatal(err)
			}
			var decoded any
			if err := json.Unmarshal(data, &decoded); err != nil {
				t.Fatal(err)
			}
			walk(decoded, tool.Name+" "+kind)
		}
	}
}

func TestRecipeDiscoveryAndExport(t *testing.T) {
	ctx, cancel := context.WithTimeout(context.Background(), 5*time.Second)
	defer cancel()
	root := t.TempDir()
	library, err := recipes.Open(root)
	if err != nil {
		t.Fatal(err)
	}
	session := connectTestClient(t, ctx, library, nil)

	saved := make(map[string]recipes.Recipe)
	for name, definition := range map[string]string{
		"legacy": `{"version":1,"table":"Inventory","key":"SKU","changes":[{"row":"007","column":"Reviewed","value":true}]}`,
		"weekly": `{"version":1,"description":"Update the weekly sales totals.","table":"Sales","key":"SKU","changes":[
			{"row":"007","column":"Amount","parameter":"amount"},
			{"row":"008","column":"Amount","parameter":"amount"},
			{"row":7,"column":"Approved","value":true},
			{"row":7,"column":"Comment","value":null}
		]}`,
		"quarterly-slide": `{"version":1,"app":"powerpoint","description":"Set the quarter on the review deck.","text_changes":[{"target":"Quarter","parameter":"quarter"}]}`,
	} {
		recipe, err := recipes.Decode(bytes.NewBufferString(definition))
		if err != nil {
			t.Fatal(err)
		}
		if err := library.Save(name, recipe); err != nil {
			t.Fatal(err)
		}
		saved[name] = recipe
	}
	if err := os.WriteFile(filepath.Join(root, "incomplete.json"), []byte("{"), 0o600); err != nil {
		t.Fatal(err)
	}

	call := func(tool string, arguments map[string]any) []byte {
		t.Helper()
		result, err := session.CallTool(ctx, &mcp.CallToolParams{Name: tool, Arguments: arguments})
		if err != nil || result.IsError {
			t.Fatalf("%s: %v, %v", tool, result, err)
		}
		raw, err := json.Marshal(result.StructuredContent)
		if err != nil {
			t.Fatal(err)
		}
		return raw
	}
	var listing recipeList
	decoder := json.NewDecoder(bytes.NewReader(call(listRecipesTool, nil)))
	decoder.DisallowUnknownFields()
	if err := decoder.Decode(&listing); err != nil {
		t.Fatal(err)
	}
	want := []recipeSummary{
		{Name: "legacy", App: "excel", Table: "Inventory"},
		{Name: "quarterly-slide", App: "powerpoint", Description: "Set the quarter on the review deck.", RequiredParameters: []string{"quarter"}},
		{Name: "weekly", App: "excel", Description: "Update the weekly sales totals.", Table: "Sales", RequiredParameters: []string{"amount"}},
	}
	if !reflect.DeepEqual(listing.Recipes, want) {
		t.Fatalf("recipe catalog = %+v, want %+v", listing.Recipes, want)
	}

	for name, expected := range saved {
		export := call(readRecipeTool, map[string]any{"name": name})
		recipe, err := recipes.Decode(bytes.NewReader(export))
		if err != nil || !reflect.DeepEqual(recipe, expected) {
			t.Fatalf("read %q returned a different recipe: %s, %v", name, export, err)
		}
	}
}

func connectTestClient(t *testing.T, ctx context.Context, library recipes.Library, scope *filescope.Scope) *mcp.ClientSession {
	t.Helper()
	serverTransport, clientTransport := mcp.NewInMemoryTransports()
	server := NewServer(data.NewCache(0), "", library, scope)
	serverSession, err := server.Connect(ctx, serverTransport, nil)
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { serverSession.Close() })
	client := mcp.NewClient(&mcp.Implementation{Name: "recipe-tools-test", Version: "1"}, nil)
	session, err := client.Connect(ctx, clientTransport, nil)
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { session.Close() })
	return session
}

func TestRecipeRunSurvivesAClientReconnect(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 5*time.Second)
	defer cancel()
	root := t.TempDir()
	library, err := recipes.Open(root)
	if err != nil {
		t.Fatal(err)
	}
	options := recipes.Options{Name: "weekly", Output: filepath.Join(root, "results")}
	run, err := library.StartRunWithID(options, "mcp", "previous-server", "weekly-test")
	if err != nil {
		t.Fatal(err)
	}
	session := connectTestClient(t, ctx, library, nil)
	read := func(id string) recipes.Run {
		t.Helper()
		result, err := session.CallTool(ctx, &mcp.CallToolParams{
			Name: readRecipeRunTool, Arguments: map[string]any{"run_id": id},
		})
		if err != nil || result.IsError {
			t.Fatalf("read run %q: %v, %v", id, result, err)
		}
		var recorded recipes.Run
		raw, err := json.Marshal(result.StructuredContent)
		if err != nil {
			t.Fatal(err)
		}
		if err := json.Unmarshal(raw, &recorded); err != nil {
			t.Fatal(err)
		}
		return recorded
	}
	if recorded := read(run.ID); recorded.Status != "unconfirmed" || recorded.Finished != nil || recorded.Output != options.Output {
		t.Fatalf("unfinished write had an unexpected outcome: %+v", recorded)
	}
	receipt := recipes.Receipt{Recipe: "weekly", Targets: []recipes.TargetResult{{Cells: 2}}}
	if err := library.FinishRun(run, receipt, nil, false); err != nil {
		t.Fatal(err)
	}
	duplicate, err := session.CallTool(ctx, &mcp.CallToolParams{
		Name: applyRecipeTool, Arguments: map[string]any{"name": "weekly", "run_id": run.ID, "output": options.Output},
	})
	if err != nil || !duplicate.IsError || !strings.Contains(duplicate.Content[0].(*mcp.TextContent).Text, "already exists") {
		t.Fatalf("unexpected retry outcome: %+v, %v", duplicate, err)
	}
	if recorded := read(run.ID); recorded.Status != "verified" || recorded.Finished == nil || recorded.Cells != 2 {
		t.Fatalf("completed outcome was lost or replaced: %+v", recorded)
	}

	failed, err := session.CallTool(ctx, &mcp.CallToolParams{
		Name: applyRecipeTool, Arguments: map[string]any{"name": "missing", "run_id": "rejected-run"},
	})
	if err != nil || !failed.IsError {
		t.Fatalf("missing recipe returned %+v, %v", failed, err)
	}
	if recorded := read("rejected-run"); recorded.Status != "failed" || recorded.Finished == nil || recorded.Recipe != "missing" {
		t.Fatalf("definitive rejection was not retained: %+v", recorded)
	}
}

func TestRemoteMCPRejectsInPlaceAndLimitsSavedJobs(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 10*time.Second)
	defer cancel()
	allowed, elsewhere := t.TempDir(), t.TempDir()
	library, err := recipes.Open(filepath.Join(allowed, "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	scope, err := filescope.New([]string{allowed})
	if err != nil {
		t.Fatal(err)
	}
	session := connectTestClient(t, ctx, library, scope)
	tools, err := session.ListTools(ctx, nil)
	if err != nil {
		t.Fatal(err)
	}
	for _, tool := range tools.Tools {
		if tool.Name == applyRecipeTool {
			raw, err := json.Marshal(tool.InputSchema)
			if err != nil || bytes.Contains(raw, []byte(`"in_place"`)) {
				t.Fatalf("in-place replay was advertised by MCP")
			}
		}
	}
	apply, err := session.CallTool(ctx, &mcp.CallToolParams{
		Name: applyRecipeTool, Arguments: map[string]any{"name": "weekly", "in_place": true},
	})
	if err == nil && (apply == nil || !apply.IsError) {
		t.Fatal("MCP accepted an in-place replay request")
	}

	put := func(path, content string) {
		t.Helper()
		if err := os.WriteFile(path, []byte(content), 0o600); err != nil {
			t.Fatal(err)
		}
	}
	put(filepath.Join(allowed, "input.csv"), "branch\nNorth\n")
	put(filepath.Join(elsewhere, "input.csv"), "branch\nSouth\n")
	makeJob := func(directory, name, input, output string) string {
		path := filepath.Join(directory, name+".json")
		put(path, fmt.Sprintf(`{"version":1,"kind":"pipeline","output":%q,
			"sources":[{"name":"sales","columns":[{"name":"branch","type":"text"}],"files":[{"path":%q}]}],
			"outputs":[{"table":"sales","file":"sales.csv"}]}`, output, input))
		return path
	}
	yes := makeJob(allowed, "approved", "input.csv", "verified")
	jobOutside := makeJob(elsewhere, "unshared", "input.csv", "verified")
	inputOutside := makeJob(allowed, "unshared-source", filepath.Join(elsewhere, "input.csv"), "denied")
	outputOutside := makeJob(allowed, "unshared-output", "input.csv", filepath.Join(elsewhere, "result"))
	call := func(job string) *mcp.CallToolResult {
		t.Helper()
		result, err := session.CallTool(ctx, &mcp.CallToolParams{Name: runJobTool, Arguments: map[string]any{"job_path": job}})
		if err != nil {
			t.Fatal(err)
		}
		return result
	}
	if result := call(yes); result.IsError {
		t.Fatalf("allowed pipeline failed: %+v", result.Content)
	}
	if file, err := os.ReadFile(filepath.Join(allowed, "verified", "sales.csv")); err != nil || string(file) != "branch\nNorth\n" {
		t.Fatalf("expected verified output: %q, %v", file, err)
	}
	for _, job := range []string{jobOutside, inputOutside, outputOutside} {
		result := call(job)
		raw, err := json.Marshal(result.Content)
		if !result.IsError || err != nil || !bytes.Contains(raw, []byte("outside the MCP allowed folders")) {
			t.Fatalf("unshared path was not refused: %+v", result.Content)
		}
	}
}

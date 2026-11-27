package jobmcp

import (
	"archive/zip"
	"bytes"
	"encoding/json"
	"errors"
	"io"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/modelcontextprotocol/go-sdk/mcp"

	"officeroutines/internal/ooxml"
	"officeroutines/internal/recipes"
)

func TestParameterValuesPreserveExcelScalars(t *testing.T) {
	var request recipeReplay
	if err := json.Unmarshal([]byte(`{"parameter_values":[
		{"name":"code","value":"001"},
		{"name":"total","number":0},
		{"name":"active","boolean":false},
		{"name":"note","clear":true},
		{"name":"empty","value":""}
	]}`), &request); err != nil {
		t.Fatal(err)
	}
	options, err := request.options()
	expected := map[string]any{"code": "001", "total": float64(0), "active": false, "note": nil, "empty": ""}
	if err != nil || !reflect.DeepEqual(options.Parameters, expected) {
		t.Fatalf("converted parameters = %+v, %v", options.Parameters, err)
	}
}

func TestParameterizedRecipePreviewAndReplayOverMCP(t *testing.T) {
	root := t.TempDir()
	library, err := recipes.Open(filepath.Join(root, "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	if err := library.Save("recipient-label", recipes.Recipe{
		Version: 1, App: ooxml.WordApp, TextChanges: []recipes.TextChange{{Target: "Recipient", Parameter: "code"}},
	}); err != nil {
		t.Fatal(err)
	}
	var archive bytes.Buffer
	docx := zip.NewWriter(&archive)
	part, err := docx.Create("word/document.xml")
	if err != nil {
		t.Fatal(err)
	}
	const document = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>
<w:sdt><w:sdtPr><w:tag w:val="Recipient"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Initial</w:t></w:r></w:sdtContent></w:sdt>
</w:p></w:body></w:document>`
	if _, err := io.WriteString(part, document); err != nil {
		t.Fatal(err)
	}
	if err := docx.Close(); err != nil {
		t.Fatal(err)
	}
	source := filepath.Join(root, "letter.docx")
	if err := os.WriteFile(source, archive.Bytes(), 0o600); err != nil {
		t.Fatal(err)
	}
	ctx := t.Context()
	session := connectTestClient(t, ctx, library, nil)
	call := func(arguments map[string]any) *mcp.CallToolResult {
		t.Helper()
		arguments["name"] = "recipient-label"
		arguments["files"] = []string{source}
		result, err := session.CallTool(ctx, &mcp.CallToolParams{Name: applyRecipeTool, Arguments: arguments})
		if err != nil {
			t.Fatal(err)
		}
		return result
	}
	parameters := []map[string]any{{"name": "code", "value": "001"}}
	expectText := func(result *mcp.CallToolResult, preview bool) {
		t.Helper()
		if result.IsError {
			t.Fatalf("recipe failed: %+v", result.Content)
		}
		var receipt recipes.Receipt
		raw, err := json.Marshal(result.StructuredContent)
		if err != nil {
			t.Fatal(err)
		}
		if err := json.Unmarshal(raw, &receipt); err != nil {
			t.Fatal(err)
		}
		if receipt.Preview != preview || len(receipt.Targets) != 1 || len(receipt.Targets[0].Text) != 1 ||
			receipt.Targets[0].Text[0].After != "001" {
			t.Fatalf("unexpected recipe receipt: %+v", receipt)
		}
	}
	expectText(call(map[string]any{"preview": true, "parameter_values": parameters}), true)
	expectText(call(map[string]any{"preview": true, "parameters": map[string]any{"code": "001"}}), true)
	output := filepath.Join(root, "copies")
	expectText(call(map[string]any{"output": output, "parameter_values": parameters}), false)
	original, err := os.ReadFile(source)
	if err != nil || !bytes.Equal(original, archive.Bytes()) {
		t.Fatalf("copy replay changed the source: %v", err)
	}

	failedOutput := filepath.Join(root, "invalid-copies")
	for _, test := range []struct {
		name string
		args map[string]any
		want string
	}{
		{"both", map[string]any{"parameter_values": parameters, "parameters": map[string]any{}}, "either"},
		{"duplicate", map[string]any{"parameter_values": []map[string]any{parameters[0], parameters[0]}}, "listed more than once"},
		{"no-value", map[string]any{"parameter_values": []map[string]any{{"name": "code"}}}, "exactly one"},
		{"two-values", map[string]any{"parameter_values": []map[string]any{{"name": "code", "value": "001", "clear": true}}}, "exactly one"},
		{"null", map[string]any{"parameter_values": []map[string]any{{"name": "code", "value": nil}}}, "validating"},
	} {
		t.Run(test.name, func(t *testing.T) {
			test.args["output"] = failedOutput
			test.args["run_id"] = test.name
			result := call(test.args)
			if !result.IsError || !strings.Contains(result.Content[0].(*mcp.TextContent).Text, test.want) {
				t.Fatalf("unexpected invalid request outcome: %+v", result)
			}
			if _, err := library.ReadRun(test.name, "test"); !errors.Is(err, os.ErrNotExist) {
				t.Fatalf("invalid arguments created a run: %v", err)
			}
		})
	}
	if _, err := os.Stat(failedOutput); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("invalid arguments published output: %v", err)
	}
}

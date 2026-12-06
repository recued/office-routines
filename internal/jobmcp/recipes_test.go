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
	"github.com/xuri/excelize/v2"

	"officeroutines/internal/data"
	"officeroutines/internal/officecli"
	"officeroutines/internal/ooxml"
	"officeroutines/internal/recipes"
)

func TestWriteTotalOverMCPWithoutASavedRecipe(t *testing.T) {
	root := t.TempDir()
	library, err := recipes.Open(filepath.Join(root, "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	file := filepath.Join(root, "reordered.xlsx")
	book := excelize.NewFile()
	defer book.Close()
	for i, row := range [][]any{{"Mar", "Note", "SKU", "Feb", "Jan"}, {180, "Keep", 19, 220, 200}, {14, "Text", "019", 21, 9}} {
		start, err := excelize.CoordinatesToCellName(1, i+1)
		if err != nil {
			t.Fatal(err)
		}
		if err := book.SetSheetRow("Sheet1", start, &row); err != nil {
			t.Fatal(err)
		}
	}
	if err := book.AddTable("Sheet1", &excelize.Table{Name: "Sales", Range: "A1:E3"}); err != nil {
		t.Fatal(err)
	}
	if err := book.SetDefinedName(&excelize.DefinedName{Name: "QuarterTotal", RefersTo: "Sheet1!$I$6"}); err != nil {
		t.Fatal(err)
	}
	if err := book.SaveAs(file); err != nil {
		t.Fatal(err)
	}
	ctx := t.Context()
	session := connectTestClient(t, ctx, library, nil)
	arguments := map[string]any{"files": []string{file}, "table": "Sales", "columns": []string{"Jan", "Feb", "Mar"},
		"row": map[string]any{"key_column": "SKU", "value": "019"}, "destination": map[string]string{"name": "QuarterTotal"}}
	call := func() recipes.Receipt {
		t.Helper()
		result, err := session.CallTool(ctx, &mcp.CallToolParams{Name: writeTotalTool, Arguments: arguments})
		if err != nil || result.IsError {
			t.Fatalf("write total failed: %+v, %v", result, err)
		}
		raw, err := json.Marshal(result.StructuredContent)
		if err != nil {
			t.Fatal(err)
		}
		var receipt recipes.Receipt
		if err := json.Unmarshal(raw, &receipt); err != nil || len(receipt.Targets) != 1 || receipt.Targets[0].Sum == nil {
			t.Fatalf("write total omitted the total receipt: %s, %v", raw, err)
		}
		return receipt
	}
	arguments["preview"] = true
	preview := call()
	if sum := preview.Targets[0].Sum; !data.ValidPreviewID(preview.PreviewID) || preview.OfficeCLICalls != 0 ||
		sum.Formula != "=SUM(E3,D3,A3)" || sum.DestinationName != "QuarterTotal" || sum.Value != nil {
		t.Fatalf("the preview did not resolve the text key and workbook name: %+v", sum)
	}
	if _, err := officecli.Resolve(); err != nil {
		t.Skipf("OfficeCLI unavailable for the write: %v", err)
	}
	// The common reference resolves the same typed row and can apply a preview
	// obtained from the original table and columns request.
	delete(arguments, "table")
	delete(arguments, "columns")
	delete(arguments, "row")
	arguments["source"] = map[string]any{"table": "Sales", "row": map[string]any{
		"key_column": "SKU", "value": "019", "columns": []string{"Jan", "Feb", "Mar"},
	}}
	delete(arguments, "preview")
	arguments["preview_id"], arguments["run_id"], arguments["output"] = preview.PreviewID, "quarter-run", filepath.Join(root, "verified")
	wrote := call()
	if sum := wrote.Targets[0].Sum; wrote.OfficeCLICalls != 1 || wrote.RunID != "quarter-run" ||
		wrote.PreviewID != preview.PreviewID || sum.Value == nil || *sum.Value != 44 {
		t.Fatalf("unexpected write total result: %+v, sum %+v", wrote, sum)
	}
	if run, err := library.ReadRun(wrote.RunID, "test"); err != nil || run.Status != "verified" || run.Recipe != recipes.WriteTotalName {
		t.Fatalf("write total could not recover its run: %+v, %v", run, err)
	}
	for _, test := range []struct {
		name, formula string
		source        map[string]string
		value         float64
	}{
		{"table-column", "=SUM(E2:E3)", map[string]string{"table": "Sales", "column": "Jan"}, 209},
		{"worksheet-row", "=SUM(3:3)", map[string]string{"worksheet": "Sheet1", "range": "3:3"}, 44},
	} {
		arguments = map[string]any{
			"files": []string{file}, "source": test.source, "destination": map[string]string{"name": "QuarterTotal"},
			"output": filepath.Join(root, test.name),
		}
		got := call().Targets[0].Sum
		if got.Formula != test.formula || got.Value == nil || *got.Value != test.value {
			t.Fatalf("%s did not verify: %+v", test.name, got)
		}
	}
	arguments = map[string]any{
		"files": []string{file}, "preview": true, "source": map[string]string{"worksheet": "Sheet1", "range": "E2:E3"},
		"table": "Sales", "columns": []string{"Jan"}, "destination": map[string]string{"name": "QuarterTotal"},
	}
	invalid, err := session.CallTool(ctx, &mcp.CallToolParams{Name: writeTotalTool, Arguments: arguments})
	if err != nil || !invalid.IsError || !strings.Contains(invalid.Content[0].(*mcp.TextContent).Text, "choose either source") {
		t.Fatalf("ambiguous total input was accepted: %+v, %v", invalid, err)
	}
	if names, err := library.Names(); err != nil || len(names) != 0 {
		t.Fatalf("the direct shortcut created a saved recipe: %v, %v", names, err)
	}
}

func TestSelectionRecipeAdvertisesLiveExcelAndRefusesFileReplay(t *testing.T) {
	root := t.TempDir()
	library, err := recipes.Open(filepath.Join(root, "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	if err := library.Save("review-sales", recipes.Recipe{Version: 1,
		FinalSelection: &data.ExcelSelection{Table: "Sales", Column: "Amount"}}); err != nil {
		t.Fatal(err)
	}
	if err := library.Save("quarter-total", recipes.Recipe{Version: 1,
		RowParameters: []recipes.RowParameter{{Name: "sku", Table: "Sales", KeyColumn: "SKU", Key: "007"}},
		Sum: &data.ExcelSum{RowSource: &data.ExcelRowSource{Table: "Sales", KeyColumn: "SKU", Key: "007", Columns: []string{"Jan", "Feb", "Mar"}},
			Destination: data.ExcelCellRef{Name: "QuarterTotal"}},
	}); err != nil {
		t.Fatal(err)
	}
	ctx := t.Context()
	session := connectTestClient(t, ctx, library, nil)
	result, err := session.CallTool(ctx, &mcp.CallToolParams{Name: listRecipesTool})
	if err != nil || result.IsError {
		t.Fatalf("list recipes failed: %+v, %v", result, err)
	}
	raw, err := json.Marshal(result.StructuredContent)
	if err != nil {
		t.Fatal(err)
	}
	var list recipeList
	if err := json.Unmarshal(raw, &list); err != nil || len(list.Recipes) != 2 ||
		list.Recipes[1].Name != "review-sales" || !list.Recipes[1].RequiresLiveExcel {
		t.Fatalf("recipe discovery missed a recipe or its live requirement: %s, %v", raw, err)
	}
	quarter := list.Recipes[0]
	if quarter.Name != "quarter-total" || !reflect.DeepEqual(quarter.RequiredParameters, []string{"sku"}) ||
		!reflect.DeepEqual(quarter.RowParameters, []rowParameterSummary{{Name: "sku", Table: "Sales", KeyColumn: "SKU", Type: "text"}}) {
		t.Fatalf("the list did not advertise the SUM row input and its type: %+v", quarter)
	}
	source := filepath.Join(root, "source.xlsx")
	if err := os.WriteFile(source, []byte("fixture must never be read as an Excel file"), 0o600); err != nil {
		t.Fatal(err)
	}
	output := filepath.Join(root, "output")
	for _, preview := range []bool{true, false} {
		result, err := session.CallTool(ctx, &mcp.CallToolParams{Name: applyRecipeTool, Arguments: map[string]any{
			"name": "review-sales", "files": []string{source}, "output": output, "preview": preview,
		}})
		if err != nil || !result.IsError || !strings.Contains(result.Content[0].(*mcp.TextContent).Text, "requires live Excel") {
			t.Fatalf("file replay was not refused before opening the fixture: %+v, %v", result, err)
		}
	}
	if _, err := os.Stat(output); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("refused replay created an output directory: %v", err)
	}
}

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

package jobmcp

import (
	"context"
	"fmt"
	"maps"
	"slices"

	"github.com/google/jsonschema-go/jsonschema"
	"github.com/modelcontextprotocol/go-sdk/mcp"

	"officeroutines/internal/data"
	"officeroutines/internal/ooxml"
	"officeroutines/internal/recipes"
)

const (
	listRecipesTool   = "officeroutines_list_recipes"
	readRecipeTool    = "officeroutines_read_recipe"
	readRecipeRunTool = "officeroutines_read_recipe_run"
)

type recipeList struct {
	Recipes []recipeSummary `json:"recipes"`
}

type recipeSummary struct {
	Name               string                `json:"name"`
	Description        string                `json:"description,omitempty"`
	App                ooxml.App             `json:"app"`
	Table              string                `json:"table,omitempty"`
	Operation          string                `json:"operation,omitempty"`
	RequiresLiveExcel  bool                  `json:"requires_live_excel,omitempty"`
	RequiredParameters []string              `json:"required_parameters,omitempty"`
	RowParameters      []rowParameterSummary `json:"row_parameters,omitempty"`
}

type rowParameterSummary struct {
	Name      string `json:"name"`
	Table     string `json:"table"`
	KeyColumn string `json:"key_column"`
	Type      string `json:"type"`
}

type recipeName struct {
	Name string `json:"name" jsonschema:"Saved recipe name from officeroutines_list_recipes"`
}

type recipeTargets struct {
	Files     []string `json:"files,omitempty" jsonschema:"Saved files in the applicable Office format"`
	Output    string   `json:"output,omitempty" jsonschema:"New directory for verified Office copies"`
	Workbook  string   `json:"workbook,omitempty" jsonschema:"Full path or alias of one connected Excel workbook"`
	Preview   bool     `json:"preview,omitempty" jsonschema:"Check targets without writing edits"`
	PreviewID *string  `json:"preview_id,omitempty" jsonschema:"Apply only while the inputs and target state from this Excel preview still match. Pass the preview_id from a prior preview call"`
	RunID     string   `json:"run_id,omitempty" jsonschema:"Unique ID supplied before a write so its outcome can be recovered after a disconnect"`
}

type recipeReplay struct {
	recipeTargets
	Name            string                 `json:"name" jsonschema:"Saved recipe name from officeroutines_list_recipes"`
	Document        string                 `json:"document,omitempty" jsonschema:"Full path or alias of one connected Word document or PowerPoint deck"`
	Parameters      map[string]any         `json:"parameters,omitempty" jsonschema:"Map of recipe parameter names to typed values. Use either parameters or parameter_values"`
	ParameterValues []recipeParameterValue `json:"parameter_values,omitempty" jsonschema:"List of named recipe parameters. Give each name exactly one of value (text), number, boolean, or clear (true). Use either parameter_values or parameters"`
}

type writeTotalRequest struct {
	recipeTargets
	recipes.Total
}

type selectExcelRequest struct {
	Workbook  string              `json:"workbook" jsonschema:"Full path or alias of a connected Excel workbook"`
	Selection data.ExcelSelection `json:"selection" jsonschema:"The Excel range, table column, or keyed row to select"`
	Preview   bool                `json:"preview,omitempty" jsonschema:"Resolve the address without changing the selection"`
	PreviewID *string             `json:"preview_id,omitempty" jsonschema:"Select the range only while the target still matches this preview"`
	RunID     string              `json:"run_id,omitempty" jsonschema:"Unique ID for recovering the outcome of a selection"`
}

type recipeParameterValue struct {
	Name    string   `json:"name" jsonschema:"Exact name from the recipe's required_parameters"`
	Text    *string  `json:"value,omitempty" jsonschema:"Text, including numeric-looking text or an empty string"`
	Number  *float64 `json:"number,omitempty" jsonschema:"Numeric Excel value"`
	Boolean *bool    `json:"boolean,omitempty" jsonschema:"Boolean Excel value"`
	Clear   bool     `json:"clear,omitempty" jsonschema:"Set to true to clear an Excel cell"`
}

func recipeReplaySchema() *jsonschema.Schema {
	schema, err := jsonschema.For[recipeReplay](nil)
	if err != nil {
		panic(err)
	}
	setPreviewIDSchema(schema)
	list := schema.Properties["parameter_values"]
	list.Type, list.Types = "array", nil
	list.MaxItems = jsonschema.Ptr(data.MaxLivePatchCells)
	fields := list.Items.Properties
	fields["name"].MinLength = jsonschema.Ptr(1)
	fields["name"].MaxLength = jsonschema.Ptr(64)
	fields["value"].MaxLength = jsonschema.Ptr(32767)
	fields["clear"].Enum = []any{true}
	// The pointer fields distinguish omission from a zero value in Go.
	// Each supplied field has one JSON type so closed schemas can describe it.
	for name, kind := range map[string]string{"value": "string", "number": "number", "boolean": "boolean"} {
		fields[name].Type, fields[name].Types = kind, nil
	}
	return schema
}

func writeTotalSchema() *jsonschema.Schema {
	schema, err := jsonschema.For[writeTotalRequest](nil)
	if err != nil {
		panic(err)
	}
	setPreviewIDSchema(schema)
	files := schema.Properties["files"]
	files.Type, files.Types = "array", nil
	columns := schema.Properties["columns"]
	columns.Type, columns.Types, columns.MinItems = "array", nil, jsonschema.Ptr(1)
	setExcelRowKeySchema(schema.Properties["row"])
	setExcelSelectionSchema(schema.Properties["source"])
	return schema
}

func selectExcelSchema() *jsonschema.Schema {
	schema, err := jsonschema.For[selectExcelRequest](nil)
	if err != nil {
		panic(err)
	}
	setPreviewIDSchema(schema)
	setExcelSelectionSchema(schema.Properties["selection"])
	return schema
}

func setExcelSelectionSchema(selection *jsonschema.Schema) {
	selection.Type, selection.Types = "object", nil
	row := selection.Properties["row"]
	setExcelRowKeySchema(row)
	columns := row.Properties["columns"]
	columns.Type, columns.Types, columns.MinItems = "array", nil, jsonschema.Ptr(1)
	columns.MaxItems = jsonschema.Ptr(255)
}

func setExcelRowKeySchema(row *jsonschema.Schema) {
	row.Type, row.Types = "object", nil
	for name, kind := range map[string]string{"value": "string", "number": "number", "boolean": "boolean"} {
		row.Properties[name].Type, row.Properties[name].Types = kind, nil
	}
}

func setPreviewIDSchema(schema *jsonschema.Schema) {
	preview := schema.Properties["preview_id"]
	preview.Type, preview.Types, preview.Pattern = "string", nil, "^[0-9a-f]{64}$"
}

func (request recipeTargets) options() (recipes.Options, error) {
	var previewID string
	if request.PreviewID != nil {
		if request.Preview || !data.ValidPreviewID(*request.PreviewID) {
			return recipes.Options{}, fmt.Errorf("supply a valid preview ID when applying an Excel recipe")
		}
		previewID = *request.PreviewID
	}
	return recipes.Options{Files: request.Files, Output: request.Output, Workbook: request.Workbook,
		Preview: request.Preview, PreviewID: previewID}, nil
}

func (request recipeReplay) options() (recipes.Options, error) {
	options, err := request.recipeTargets.options()
	if err != nil {
		return recipes.Options{}, err
	}
	parameters := request.Parameters
	if request.ParameterValues != nil {
		if parameters != nil {
			return recipes.Options{}, fmt.Errorf("use either parameter_values or parameters")
		}
		parameters = make(map[string]any, len(request.ParameterValues))
		for _, entry := range request.ParameterValues {
			if _, exists := parameters[entry.Name]; exists {
				return recipes.Options{}, fmt.Errorf("recipe parameter %q is listed more than once", entry.Name)
			}
			value, err := entry.resolve()
			if err != nil {
				return recipes.Options{}, err
			}
			parameters[entry.Name] = value
		}
	}
	options.Name, options.Document, options.Parameters = request.Name, request.Document, parameters
	return options, nil
}

func (entry recipeParameterValue) resolve() (any, error) {
	var values []any
	if entry.Text != nil {
		values = append(values, *entry.Text)
	}
	if entry.Number != nil {
		values = append(values, *entry.Number)
	}
	if entry.Boolean != nil {
		values = append(values, *entry.Boolean)
	}
	if entry.Clear {
		values = append(values, nil)
	}
	if len(values) != 1 {
		return nil, fmt.Errorf("recipe parameter %q needs exactly one of value, number, boolean, or clear", entry.Name)
	}
	return values[0], nil
}

type recipeRunRequest struct {
	RunID string `json:"run_id" jsonschema:"ID supplied when calling officeroutines_apply_recipe or returned in its receipt"`
}

func addRecipeReaders(server *mcp.Server, library recipes.Library, instance string) {
	mcp.AddTool(server, &mcp.Tool{
		Name:        listRecipesTool,
		Description: "Discover saved recipes by name, description, Office app, target table, operation, and required parameters. Includes expected Excel key types for row parameters and whether recipes require live Excel.",
		Annotations: &mcp.ToolAnnotations{ReadOnlyHint: true},
	}, func(ctx context.Context, _ *mcp.CallToolRequest, _ struct{}) (*mcp.CallToolResult, recipeList, error) {
		names, err := library.Names()
		if err != nil {
			return nil, recipeList{}, err
		}
		result := recipeList{Recipes: make([]recipeSummary, 0, len(names))}
		for _, name := range names {
			if err := ctx.Err(); err != nil {
				return nil, recipeList{}, err
			}
			recipe, err := library.Load(name)
			if err == nil {
				result.Recipes = append(result.Recipes, summarizeRecipe(name, recipe))
			}
		}
		return nil, result, nil
	})
	mcp.AddTool(server, &mcp.Tool{
		Name:        readRecipeTool,
		Description: "Pass name (the exact saved recipe name) to read the complete recipe JSON, including its description and recorded edits, for inspection or export.",
		Annotations: &mcp.ToolAnnotations{ReadOnlyHint: true},
		// Excel edits store literal JSON values, so their wire types vary by cell.
		OutputSchema: map[string]any{"type": "object"},
	}, func(_ context.Context, _ *mcp.CallToolRequest, options recipeName) (*mcp.CallToolResult, recipes.Recipe, error) {
		recipe, err := library.Load(options.Name)
		return nil, recipe, err
	})
	mcp.AddTool(server, &mcp.Tool{
		Name:        readRecipeRunTool,
		Description: "Pass run_id to check the stored outcome of a recipe write, including after reconnecting. Returns its status and the result directory or workbook. An unconfirmed outcome needs inspection before retrying.",
		Annotations: &mcp.ToolAnnotations{ReadOnlyHint: true},
	}, func(_ context.Context, _ *mcp.CallToolRequest, options recipeRunRequest) (*mcp.CallToolResult, recipes.Run, error) {
		run, err := library.ReadRun(options.RunID, instance)
		return nil, run, err
	})
}

func summarizeRecipe(name string, recipe recipes.Recipe) recipeSummary {
	parameters := make(map[string]struct{})
	for _, change := range recipe.Changes {
		parameters[change.Parameter] = struct{}{}
	}
	for _, change := range recipe.TextChanges {
		parameters[change.Parameter] = struct{}{}
	}
	var rowParameters []rowParameterSummary
	for _, parameter := range recipe.RowParameters {
		parameters[parameter.Name] = struct{}{}
		rowParameters = append(rowParameters, rowParameterSummary{
			Name: parameter.Name, Table: parameter.Table, KeyColumn: parameter.KeyColumn, Type: parameter.KeyType(),
		})
	}
	delete(parameters, "")
	operation := ""
	if recipe.Sum != nil || len(recipe.Sums) != 0 {
		operation = "sum"
	}
	return recipeSummary{
		Name: name, Description: recipe.Description, App: recipe.Host(), Table: recipe.Table, Operation: operation,
		RequiredParameters: slices.Sorted(maps.Keys(parameters)), RowParameters: rowParameters, RequiresLiveExcel: recipe.RequiresLiveExcel(),
	}
}

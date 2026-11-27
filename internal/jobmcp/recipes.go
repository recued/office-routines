package jobmcp

import (
	"context"
	"maps"
	"slices"

	"github.com/modelcontextprotocol/go-sdk/mcp"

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
	Name               string    `json:"name"`
	Description        string    `json:"description,omitempty"`
	App                ooxml.App `json:"app"`
	Table              string    `json:"table,omitempty"`
	RequiredParameters []string  `json:"required_parameters,omitempty"`
}

type recipeName struct {
	Name string `json:"name" jsonschema:"Saved recipe name from officeroutines_list_recipes"`
}

type recipeReplay struct {
	Name       string         `json:"name" jsonschema:"Saved recipe name from officeroutines_list_recipes"`
	Files      []string       `json:"files,omitempty" jsonschema:"Saved files in the recipe's Office format"`
	Output     string         `json:"output,omitempty" jsonschema:"New directory for verified Office copies"`
	Workbook   string         `json:"workbook,omitempty" jsonschema:"Full path or alias of one connected Excel workbook"`
	Document   string         `json:"document,omitempty" jsonschema:"Full path or alias of one connected Word document or PowerPoint deck"`
	Preview    bool           `json:"preview,omitempty" jsonschema:"Check targets without writing edits"`
	Parameters map[string]any `json:"parameters,omitempty" jsonschema:"Typed values for the recipe's named parameters"`
	RunID      string         `json:"run_id,omitempty" jsonschema:"Unique ID supplied before a write so its outcome can be recovered after a disconnect"`
}

func (request recipeReplay) options() recipes.Options {
	return recipes.Options{
		Name: request.Name, Files: request.Files, Output: request.Output,
		Workbook: request.Workbook, Document: request.Document, Preview: request.Preview,
		Parameters: request.Parameters,
	}
}

type recipeRunRequest struct {
	RunID string `json:"run_id" jsonschema:"ID supplied when calling officeroutines_apply_recipe or returned in its receipt"`
}

func addRecipeReaders(server *mcp.Server, library recipes.Library, instance string) {
	mcp.AddTool(server, &mcp.Tool{
		Name:        listRecipesTool,
		Description: "Discover saved recipes by name, user-provided description, Office app, target table, and required parameters. Use this to choose a recipe for the user's request.",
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
	delete(parameters, "")
	return recipeSummary{
		Name: name, Description: recipe.Description, App: recipe.Host(), Table: recipe.Table,
		RequiredParameters: slices.Sorted(maps.Keys(parameters)),
	}
}

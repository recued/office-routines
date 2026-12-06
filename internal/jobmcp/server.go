package jobmcp

import (
	"context"
	"crypto/rand"
	"errors"
	"fmt"
	"os"
	"strings"

	"github.com/modelcontextprotocol/go-sdk/mcp"

	"officeroutines/internal/data"
	"officeroutines/internal/documentbatch"
	"officeroutines/internal/filescope"
	"officeroutines/internal/jobs"
	"officeroutines/internal/liveexcel"
	"officeroutines/internal/recipes"
)

const (
	runJobTool      = "officeroutines_run_job"
	applyRecipeTool = "officeroutines_apply_recipe"
	writeTotalTool  = "officeroutines_write_total"
	selectExcelTool = "officeroutines_select_excel"
)

// NewServer keeps one cache for the lifetime of the local MCP process.
func NewServer(cache *data.Cache, excelConnection string, library recipes.Library, scope *filescope.Scope) *mcp.Server {
	server := mcp.NewServer(&mcp.Implementation{Name: "officeroutines", Title: "OfficeRoutines", Version: "0.1.0"}, nil)
	instance := rand.Text()
	addRecipeReaders(server, library, instance)
	active := make(chan struct{}, 1)
	addCommandTools(server, scope, active, excelConnection,
		documentbatch.Store{Directory: library.BatchRunsDirectory(), Instance: instance})
	mcp.AddTool(server, &mcp.Tool{
		Name:        runJobTool,
		Description: "Run an OfficeRoutines job over saved files or connected Excel tables. Return checked files or a verified live table update.",
	}, func(ctx context.Context, _ *mcp.CallToolRequest, options jobs.Options) (*mcp.CallToolResult, jobs.Receipt, error) {
		// Run one job at a time so simultaneous tool calls share the process
		// without multiplying its active workspaces.
		select {
		case active <- struct{}{}:
			defer func() { <-active }()
		case <-ctx.Done():
			return nil, jobs.Receipt{}, ctx.Err()
		}
		receipt, err := jobs.Run(scope.Context(ctx), options, cache, excelConnection)
		return nil, receipt, err
	})
	runRecipe := func(ctx context.Context, options recipes.Options, runID string,
		apply func(context.Context, recipes.Options, recipes.LiveBackend) (recipes.Receipt, error)) (*mcp.CallToolResult, recipes.Receipt, error) {
		select {
		case active <- struct{}{}:
			defer func() { <-active }()
		case <-ctx.Done():
			return nil, recipes.Receipt{}, ctx.Err()
		}
		ctx = scope.Context(ctx)
		var err error
		if options.Output, err = filescope.Destination(ctx, options.Output); err != nil {
			return nil, recipes.Receipt{}, err
		}
		for i, file := range options.Files {
			options.Files[i], err = filescope.Source(ctx, file)
			if err != nil {
				return nil, recipes.Receipt{}, err
			}
		}
		var live recipes.LiveBackend
		if (options.Workbook != "" || options.Document != "") && excelConnection != "" {
			client := liveexcel.NewClient(excelConnection)
			defer client.Close()
			live = client
		}
		if options.Preview {
			receipt, err := apply(ctx, options, live)
			return nil, receipt, err
		}
		if err := ctx.Err(); err != nil {
			return nil, recipes.Receipt{}, err
		}
		run, err := library.StartRunWithID(options, "mcp", instance, runID)
		if errors.Is(err, os.ErrExist) {
			return nil, recipes.Receipt{}, fmt.Errorf("recipe run %q already exists. Read its outcome with %s", run.ID, readRecipeRunTool)
		}
		if err != nil {
			return nil, recipes.Receipt{}, err
		}
		receipt, applyErr := apply(ctx, options, live)
		if err := library.FinishRun(run, receipt, applyErr, liveexcel.WriteUnconfirmed(applyErr)); err != nil {
			return nil, recipes.Receipt{}, errors.Join(applyErr, fmt.Errorf("could not save the result of recipe run %q. Inspect the outcome before retrying: %w", run.ID, err))
		}
		receipt.RunID = run.ID
		return nil, receipt, applyErr
	}
	mcp.AddTool(server, &mcp.Tool{
		Name:        applyRecipeTool,
		Description: "Apply a saved OfficeRoutines recipe. For verified copies, pass name (exact recipe name), files (array of saved file paths), and output (new directory). For live replay, pass name and either workbook (Excel path or alias) or document (Word or PowerPoint path or alias). Supply named values through parameter_values or parameters. Use preview=true to check without writing. Excel previews include resolved cells and before and after values. Pass preview_id with an Excel write to apply that specific preview only while it still matches. Supply a unique run_id to recover a write. Find recipes with officeroutines_list_recipes.",
		InputSchema: recipeReplaySchema(),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request recipeReplay) (*mcp.CallToolResult, recipes.Receipt, error) {
		options, err := request.options()
		if err != nil {
			return nil, recipes.Receipt{}, err
		}
		return runRecipe(ctx, options, request.RunID, library.Apply)
	})
	mcp.AddTool(server, &mcp.Tool{
		Name:        writeTotalTool,
		Description: "Write and verify an Excel SUM in one call. Use source with worksheet and range (such as B2:D20, B:B, or 7:7), table and column, or table and a typed row key with its column headers. The table, columns, and optional row form also works. Choose a workbook-scoped destination name or a worksheet and cell. Use workbook for live Excel, or files and a new output directory for verified XLSX copies. Preview resolves the formula without writing. Supply preview_id to apply that preview and run_id to recover a write outcome.",
		InputSchema: writeTotalSchema(),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request writeTotalRequest) (*mcp.CallToolResult, recipes.Receipt, error) {
		options, err := request.options()
		if err != nil {
			return nil, recipes.Receipt{}, err
		}
		total, err := request.Total.Recipe()
		if err != nil {
			return nil, recipes.Receipt{}, err
		}
		options.Name = recipes.WriteTotalName
		return runRecipe(ctx, options, request.RunID, total.Apply)
	})
	mcp.AddTool(server, &mcp.Tool{
		Name:        selectExcelTool,
		Description: "Select and verify cells in one connected Excel workbook. In selection pass a worksheet and A1 range, a table and column header, or a table and typed row key. A row can include column headers or select the whole table row. Set preview=true to resolve the address without moving the highlight. Pass preview_id to use that preview and run_id to recover the outcome.",
		InputSchema: selectExcelSchema(),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request selectExcelRequest) (*mcp.CallToolResult, recipes.Receipt, error) {
		if strings.TrimSpace(request.Workbook) == "" {
			return nil, recipes.Receipt{}, fmt.Errorf("choose an open, connected Excel workbook")
		}
		if err := request.Selection.Validate(); err != nil {
			return nil, recipes.Receipt{}, err
		}
		options, err := (recipeTargets{Workbook: request.Workbook, Preview: request.Preview, PreviewID: request.PreviewID}).options()
		if err != nil {
			return nil, recipes.Receipt{}, err
		}
		options.Name = recipes.SelectExcelName
		recipe := recipes.Recipe{Version: recipes.Version, FinalSelection: &request.Selection}
		return runRecipe(ctx, options, request.RunID, recipe.Apply)
	})
	return server
}

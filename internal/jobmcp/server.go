package jobmcp

import (
	"context"
	"crypto/rand"
	"errors"
	"fmt"
	"os"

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
)

// NewServer keeps one cache for the lifetime of the local MCP process.
func NewServer(cache *data.Cache, excelConnection string, library recipes.Library, scope *filescope.Scope) *mcp.Server {
	server := mcp.NewServer(&mcp.Implementation{Name: "officeroutines", Title: "OfficeRoutines", Version: "0.1.0"}, nil)
	instance := rand.Text()
	addRecipeReaders(server, library, instance)
	active := make(chan struct{}, 1)
	addDocumentBatches(server, documentbatch.Store{Directory: library.BatchRunsDirectory(), Instance: instance}, excelConnection, scope, active)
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
	mcp.AddTool(server, &mcp.Tool{
		Name:        applyRecipeTool,
		Description: "Apply a saved OfficeRoutines recipe. For verified copies, pass name (exact recipe name), files (array of saved file paths), and output (new directory). For live replay, pass name and either workbook (Excel path or alias) or document (Word or PowerPoint path or alias). Supply named values through parameter_values or parameters. Use preview=true to check without writing and a unique run_id to recover a write. Find recipes with officeroutines_list_recipes.",
		InputSchema: recipeReplaySchema(),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request recipeReplay) (*mcp.CallToolResult, recipes.Receipt, error) {
		options, err := request.options()
		if err != nil {
			return nil, recipes.Receipt{}, err
		}
		select {
		case active <- struct{}{}:
			defer func() { <-active }()
		case <-ctx.Done():
			return nil, recipes.Receipt{}, ctx.Err()
		}
		ctx = scope.Context(ctx)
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
			receipt, err := library.Apply(ctx, options, live)
			return nil, receipt, err
		}
		if err := ctx.Err(); err != nil {
			return nil, recipes.Receipt{}, err
		}
		run, err := library.StartRunWithID(options, "mcp", instance, request.RunID)
		if errors.Is(err, os.ErrExist) {
			return nil, recipes.Receipt{}, fmt.Errorf("recipe run %q already exists. Read its outcome with %s", run.ID, readRecipeRunTool)
		}
		if err != nil {
			return nil, recipes.Receipt{}, err
		}
		receipt, applyErr := library.Apply(ctx, options, live)
		if err := library.FinishRun(run, receipt, applyErr, liveexcel.WriteUnconfirmed(applyErr)); err != nil {
			return nil, recipes.Receipt{}, errors.Join(applyErr, fmt.Errorf("could not save the result of recipe run %q. Inspect the outcome before retrying: %w", run.ID, err))
		}
		receipt.RunID = run.ID
		return nil, receipt, applyErr
	})
	return server
}

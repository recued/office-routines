package jobmcp

import (
	"context"

	"github.com/modelcontextprotocol/go-sdk/mcp"

	"officerelay/internal/data"
	"officerelay/internal/jobs"
)

// NewServer keeps one cache for the lifetime of the local MCP process.
func NewServer(cache *data.Cache, excelConnection string) *mcp.Server {
	server := mcp.NewServer(&mcp.Implementation{Name: "officerelay", Version: "0.1.0"}, nil)
	active := make(chan struct{}, 1)
	mcp.AddTool(server, &mcp.Tool{
		Name:        "officerelay_run_job",
		Description: "Run an OfficeRelay job over saved files or connected Excel tables. Return checked files or a verified live table update.",
	}, func(ctx context.Context, _ *mcp.CallToolRequest, options jobs.Options) (*mcp.CallToolResult, jobs.Receipt, error) {
		// Run one job at a time so simultaneous tool calls share the process
		// without multiplying its active workspaces.
		select {
		case active <- struct{}{}:
			defer func() { <-active }()
		case <-ctx.Done():
			return nil, jobs.Receipt{}, ctx.Err()
		}
		receipt, err := jobs.Run(ctx, options, cache, excelConnection)
		return nil, receipt, err
	})
	return server
}

package jobmcp

import (
	"context"
	"fmt"
	"time"

	"github.com/google/jsonschema-go/jsonschema"
	"github.com/modelcontextprotocol/go-sdk/mcp"

	"officeroutines/internal/documentbatch"
	"officeroutines/internal/filescope"
	"officeroutines/internal/liveexcel"
)

const (
	documentBatchTool = "officeroutines_batch"
	readBatchRunTool  = "officeroutines_read_batch_run"
)

type batchRunLookup struct {
	RunID   string `json:"run_id"`
	Backend string `json:"backend,omitempty" jsonschema:"Backend used for the original batch, saved by default"`
}

func documentBatchSchema() *jsonschema.Schema {
	schema, err := jsonschema.For[documentbatch.Request](nil)
	if err != nil {
		panic(err)
	}
	schema.Properties["backend"].Enum = []any{"saved", "live"}
	commands := schema.Properties["commands"]
	commands.Type, commands.Types = "array", nil
	commands.MinItems, commands.MaxItems = jsonschema.Ptr(1), jsonschema.Ptr(documentbatch.MaxCommands)
	commands.Items.Properties["command"].Enum = []any{"get", "query", "view", "set", "add", "remove", "move", "swap"}
	documentPropertySchema(commands.Items.Properties["props"])
	return schema
}

func documentPropertySchema(props *jsonschema.Schema) {
	props.Type, props.Types = "array", nil
	props.MaxItems = jsonschema.Ptr(200)
	for name, kind := range map[string]string{"value": "string", "number": "number", "boolean": "boolean"} {
		props.Items.Properties[name].Type, props.Items.Properties[name].Types = kind, nil
	}
}

type runDocumentBatch func(context.Context, documentbatch.Request) (documentbatch.Receipt, error)

func addDocumentBatches(server *mcp.Server, store documentbatch.Store, connection string, scope *filescope.Scope, active chan struct{}) {
	run := func(ctx context.Context, request documentbatch.Request) (documentbatch.Receipt, error) {
		if err := request.Validate(); err != nil {
			return documentbatch.Receipt{}, err
		}
		select {
		case active <- struct{}{}:
			defer func() { <-active }()
		case <-ctx.Done():
			return documentbatch.Receipt{}, ctx.Err()
		}
		if err := ctx.Err(); err != nil {
			return documentbatch.Receipt{}, err
		}
		request.AssignRunID()
		var receipt documentbatch.Receipt
		var err error
		if request.Backend == "live" {
			if connection == "" {
				return receipt, fmt.Errorf("live documents require an OfficeRoutines companion connection")
			}
			client := liveexcel.NewClient(connection)
			defer client.Close()
			receipt, err = client.DocumentBatch(ctx, request)
			if liveexcel.WriteUnconfirmed(err) {
				receipt = documentbatch.Receipt{RunID: request.RunID, File: request.File, Backend: request.Backend,
					Started: time.Now().UTC(), Outcome: documentbatch.Outcome{Status: documentbatch.Unconfirmed, Message: err.Error()}}
				err = nil
			}
		} else {
			ctx = scope.Context(ctx)
			request.File, err = filescope.Source(ctx, request.File)
			if err != nil {
				return receipt, err
			}
			receipt, err = store.Run(request, func() documentbatch.Outcome {
				if connection != "" && request.Writes() {
					client := liveexcel.NewClient(connection)
					defer client.Close()
					if _, err := client.Version(ctx, request.File); err == nil {
						return documentbatch.Outcome{Status: documentbatch.Failed, Message: "The document is open in the companion. Choose the live backend or close it in Office."}
					}
				}
				return documentbatch.Saved(ctx, request)
			})
		}
		return receipt, err
	}
	addDocumentTools(server, run, connection)
	// Each individual read result follows the document backend's structure.
	resultSchema := map[string]any{"type": "object"}
	mcp.AddTool(server, &mcp.Tool{
		Name:         documentBatchTool,
		Description:  "Execute an ordered batch against one Office document. Use officeroutines_help to discover live operations. Saved writes stage and verify a copy before replacement. Live writes verify values and attempt guarded rollback on failure. Use run_id to recover a lost reply without repeating the batch.",
		InputSchema:  documentBatchSchema(),
		OutputSchema: resultSchema,
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request documentbatch.Request) (*mcp.CallToolResult, documentbatch.Receipt, error) {
		return documentWriteResult(run(ctx, request))
	})
	mcp.AddTool(server, &mcp.Tool{
		Name:         readBatchRunTool,
		Description:  "Recover a document batch outcome by run_id using the backend of the original request.",
		Annotations:  &mcp.ToolAnnotations{ReadOnlyHint: true},
		OutputSchema: resultSchema,
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request batchRunLookup) (*mcp.CallToolResult, documentbatch.Receipt, error) {
		switch request.Backend {
		case "", "saved":
			receipt, err := store.Read(request.RunID)
			if err == nil && receipt.Backend != "saved" {
				return nil, documentbatch.Receipt{}, fmt.Errorf("read this batch with its live backend")
			}
			if err == nil {
				_, err = filescope.Destination(scope.Context(ctx), receipt.File)
			}
			return nil, receipt, err
		case "live":
			if connection == "" {
				return nil, documentbatch.Receipt{}, fmt.Errorf("live batches require an OfficeRoutines companion connection")
			}
			client := liveexcel.NewClient(connection)
			defer client.Close()
			receipt, err := client.DocumentBatchRun(ctx, request.RunID)
			return nil, receipt, err
		default:
			return nil, documentbatch.Receipt{}, fmt.Errorf("choose the saved or live batch backend")
		}
	})
}

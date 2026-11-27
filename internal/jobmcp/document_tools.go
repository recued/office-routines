package jobmcp

import (
	"context"
	"encoding/json"
	"fmt"
	"slices"
	"time"

	"github.com/google/jsonschema-go/jsonschema"
	"github.com/modelcontextprotocol/go-sdk/mcp"

	"officeroutines/internal/documentbatch"
	"officeroutines/internal/liveexcel"
	"officeroutines/internal/officecli"
)

type documentReference struct {
	File    string `json:"file" jsonschema:"Full saved file path, or connected document path or alias for live"`
	Backend string `json:"backend,omitempty" jsonschema:"Use live for a connected Office pane. The default is saved."`
}

type documentGet struct {
	documentReference
	Path  string `json:"path,omitempty" jsonschema:"Element path. In live Office, omit for the document outline."`
	Depth *int   `json:"depth,omitempty" jsonschema:"Saved element expansion depth"`
}

type documentQuery struct {
	documentReference
	Selector string `json:"selector" jsonschema:"Element selector. Use officeroutines_help for live selectors."`
}

type documentView struct {
	documentReference
	Mode string `json:"mode,omitempty" jsonschema:"View mode such as outline. Use officeroutines_help for supported live modes."`
}

type documentSet struct {
	documentReference
	Path  string                   `json:"path"`
	Props []documentbatch.Property `json:"props" jsonschema:"Properties with exactly one value, number, or boolean per entry"`
	RunID string                   `json:"run_id,omitempty" jsonschema:"Unique ID for recovering this edit without applying it twice"`
}

type documentHelp struct {
	Backend string `json:"backend,omitempty" jsonschema:"Use live to discover connected Office documents and their supported operations"`
	File    string `json:"file,omitempty" jsonschema:"Optional connected document path or alias for live help"`
	Format  string `json:"format,omitempty"`
	Element string `json:"element,omitempty"`
}

type documentReadResult struct {
	Backend string          `json:"backend"`
	File    string          `json:"file"`
	Result  json.RawMessage `json:"result"`
}

type documentHelpResult struct {
	Backend   string                    `json:"backend"`
	Formats   []string                  `json:"formats,omitempty"`
	Commands  []string                  `json:"commands,omitempty"`
	Documents *[]liveexcel.LiveDocument `json:"documents,omitempty"`
	Reference json.RawMessage           `json:"reference,omitempty"`
	Note      string                    `json:"note,omitempty"`
}

func documentToolSchema[T any]() *jsonschema.Schema {
	schema, err := jsonschema.For[T](nil)
	if err != nil {
		panic(err)
	}
	schema.Properties["backend"].Enum = []any{"saved", "live"}
	return schema
}

func documentWriteResult(receipt documentbatch.Receipt, err error) (*mcp.CallToolResult, documentbatch.Receipt, error) {
	return &mcp.CallToolResult{IsError: receipt.Status != documentbatch.Verified}, receipt, err
}

func addDocumentTools(server *mcp.Server, run runDocumentBatch, connection string) {
	read := func(ctx context.Context, ref documentReference, cmd documentbatch.Command) (*mcp.CallToolResult, documentReadResult, error) {
		receipt, err := run(ctx, documentbatch.Request{File: ref.File, Backend: ref.Backend, Commands: []documentbatch.Command{cmd}})
		if err != nil {
			return nil, documentReadResult{}, err
		}
		if receipt.Status != documentbatch.Verified || len(receipt.Results) != 1 {
			return nil, documentReadResult{}, fmt.Errorf("document %s: %s", cmd.Command, receipt.Message)
		}
		return nil, documentReadResult{Backend: receipt.Backend, File: receipt.File, Result: receipt.Results[0]}, nil
	}
	readOnly := &mcp.ToolAnnotations{ReadOnlyHint: true}
	resultSchema := map[string]any{"type": "object"}
	mcp.AddTool(server, &mcp.Tool{
		Name:         "officeroutines_get",
		Description:  "Read an Office element by path. For unsaved edits in a connected pane, use backend live and its path or alias. An empty live path reads the outline.",
		Annotations:  readOnly,
		InputSchema:  documentToolSchema[documentGet](),
		OutputSchema: resultSchema,
	}, func(ctx context.Context, _ *mcp.CallToolRequest, args documentGet) (*mcp.CallToolResult, documentReadResult, error) {
		return read(ctx, args.documentReference, documentbatch.Command{Command: "get", Path: args.Path, Depth: args.Depth})
	})
	mcp.AddTool(server, &mcp.Tool{
		Name:         "officeroutines_query",
		Description:  "Find document elements and their paths. Use backend live for a connected pane. Discover its selectors with officeroutines_help.",
		Annotations:  readOnly,
		InputSchema:  documentToolSchema[documentQuery](),
		OutputSchema: resultSchema,
	}, func(ctx context.Context, _ *mcp.CallToolRequest, args documentQuery) (*mcp.CallToolResult, documentReadResult, error) {
		return read(ctx, args.documentReference, documentbatch.Command{Command: "query", Selector: args.Selector})
	})
	mcp.AddTool(server, &mcp.Tool{
		Name:         "officeroutines_view",
		Description:  "Read an outline or other supported view of an Office document. Use backend live for a connected pane.",
		Annotations:  readOnly,
		InputSchema:  documentToolSchema[documentView](),
		OutputSchema: resultSchema,
	}, func(ctx context.Context, _ *mcp.CallToolRequest, args documentView) (*mcp.CallToolResult, documentReadResult, error) {
		return read(ctx, args.documentReference, documentbatch.Command{Command: "view", Mode: args.Mode})
	})
	setSchema := documentToolSchema[documentSet]()
	documentPropertySchema(setSchema.Properties["props"])
	setSchema.Properties["props"].MinItems = jsonschema.Ptr(1)
	mcp.AddTool(server, &mcp.Tool{
		Name:         "officeroutines_set",
		Description:  "Edit an Office element and verify the result. Use backend live for a connected pane. A live failure triggers guarded rollback. Use a unique run_id to recover the outcome.",
		InputSchema:  setSchema,
		OutputSchema: resultSchema,
	}, func(ctx context.Context, _ *mcp.CallToolRequest, args documentSet) (*mcp.CallToolResult, documentbatch.Receipt, error) {
		return documentWriteResult(run(ctx, documentbatch.Request{
			File: args.File, Backend: args.Backend, RunID: args.RunID,
			Commands: []documentbatch.Command{{Command: "set", Path: args.Path, Props: args.Props}},
		}))
	})
	helpSchema := documentToolSchema[documentHelp]()
	helpSchema.Properties["format"].Enum = []any{"xlsx", "docx", "pptx"}
	mcp.AddTool(server, &mcp.Tool{
		Name:         "officeroutines_help",
		Description:  "Show the Office document tool reference. Use backend live to list connected documents, commands, paths, and supported properties. Optionally filter by file path, alias, format, or element.",
		Annotations:  readOnly,
		InputSchema:  helpSchema,
		OutputSchema: resultSchema,
	}, func(ctx context.Context, _ *mcp.CallToolRequest, args documentHelp) (*mcp.CallToolResult, documentHelpResult, error) {
		result, err := args.reference(ctx, connection)
		return nil, result, err
	})
}

func (args documentHelp) reference(ctx context.Context, connection string) (documentHelpResult, error) {
	if args.Backend == "live" {
		if connection == "" {
			return documentHelpResult{}, fmt.Errorf("live documents require an OfficeRoutines companion connection")
		}
		client := liveexcel.NewClient(connection)
		defer client.Close()
		documents, err := client.LiveDocuments(ctx, args.File)
		if err != nil {
			return documentHelpResult{}, err
		}
		documents = slices.DeleteFunc(documents, func(doc liveexcel.LiveDocument) bool {
			matchElement := args.Element == "" || slices.Contains(doc.Selectors, args.Element) ||
				args.Element == "cell" && doc.Property == "value"
			return args.Format != "" && doc.Format != args.Format || !matchElement
		})
		return documentHelpResult{Backend: "live", Documents: &documents,
			Note: "Use a returned file or alias with backend live. Save the verified edits in Office."}, nil
	}
	if args.File != "" || args.Element != "" && args.Format == "" {
		return documentHelpResult{}, fmt.Errorf("file is for live help; choose a format when specifying a saved element")
	}
	result := documentHelpResult{
		Backend: "saved", Formats: []string{"xlsx", "docx", "pptx"},
		Commands: []string{"get", "view", "query", "set", "batch", "help"},
		Note:     "Use a full path to a closed file. The installed OfficeCLI reference describes element paths. Writes accept document-local properties supported by OfficeRoutines batches.",
	}
	if args.Format == "" {
		return result, nil
	}
	ctx, cancel := context.WithTimeout(ctx, 10*time.Second)
	defer cancel()
	reference, err := (&officecli.Client{}).DocumentHelp(ctx, args.Format, args.Element)
	if err != nil {
		return documentHelpResult{}, err
	}
	result.Reference = reference
	return result, nil
}

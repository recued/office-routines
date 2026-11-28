package jobmcp

import (
	"context"
	"encoding/json"
	"errors"

	"github.com/google/jsonschema-go/jsonschema"
	"github.com/modelcontextprotocol/go-sdk/mcp"

	"officeroutines/internal/documentbatch"
	"officeroutines/internal/filescope"
	"officeroutines/internal/liveexcel"
	"officeroutines/internal/officecli"
	"officeroutines/internal/officecmd"
)

const (
	getTool    = "officeroutines_get"
	queryTool  = "officeroutines_query"
	viewTool   = "officeroutines_view"
	setTool    = "officeroutines_set"
	addTool    = "officeroutines_add"
	removeTool = "officeroutines_remove"
	moveTool   = "officeroutines_move"
	batchTool  = "officeroutines_batch"
	createTool = "officeroutines_create"
	helpTool   = "officeroutines_help"
	saveTool   = "officeroutines_save"
	copyTool   = "officeroutines_copy"
	runTool    = "officeroutines_read_batch_run"
)

// runIDPattern is the run ID rule receipts share with recipe runs.
const runIDPattern = `^[A-Za-z0-9][A-Za-z0-9_-]{0,63}$`

type getRequest struct {
	File  string `json:"file" jsonschema:"Full path of a .xlsx, .docx, or .pptx file, or the alias of a document open in Office with its OfficeRoutines pane"`
	Path  string `json:"path,omitempty" jsonschema:"Element path, such as /Sheet1/A1, /Sheet1/A1:C4, /body/p[1], or /slide[1]/shape[1]. Defaults to the document root"`
	Depth *int   `json:"depth,omitempty" jsonschema:"Child levels to include (default 1)"`
}

type queryRequest struct {
	File     string `json:"file" jsonschema:"Full path of a .xlsx, .docx, or .pptx file, or the alias of a document open in Office with its OfficeRoutines pane"`
	Selector string `json:"selector" jsonschema:"CSS-like selector, such as paragraph, cell, shape, or paragraph[style=Heading1]"`
}

type viewRequest struct {
	File string `json:"file" jsonschema:"Full path of a .xlsx, .docx, or .pptx file, or the alias of a document open in Office with its OfficeRoutines pane"`
	Mode string `json:"mode" jsonschema:"text, annotated, outline, stats, or issues"`
}

type setRequest struct {
	File  string           `json:"file" jsonschema:"Full path of a .xlsx, .docx, or .pptx file, or the alias of a document open in Office with its OfficeRoutines pane. To change a copy, name the copy"`
	Path  string           `json:"path" jsonschema:"Element path, such as /Sheet1/B2, /body/p[1], or /slide[1]/shape[1]"`
	Props []officecmd.Prop `json:"props" jsonschema:"Properties to write"`
	Save  *bool            `json:"save,omitempty" jsonschema:"true (the default) saves the change in the file; false keeps it on screen in Office without saving, opening a closed file there with its OfficeRoutines pane"`
	RunID string           `json:"run_id,omitempty" jsonschema:"A unique ID for this change, up to 64 letters, digits, hyphens, or underscores. Repeating a call with the same run_id returns its recorded outcome instead of applying it again; officeroutines_read_batch_run reads it after a lost reply"`
}

type addRequest struct {
	File   string           `json:"file" jsonschema:"Full path of a .xlsx, .docx, or .pptx file, or the alias of a document open in Office with its OfficeRoutines pane. To change a copy, name the copy"`
	Parent string           `json:"parent" jsonschema:"Parent path: a sheet such as /Sheet1, /body in a document, or / for a new slide"`
	Type   string           `json:"type,omitempty" jsonschema:"Element type, such as row, cell, sheet, paragraph, table, slide, or shape"`
	From   string           `json:"from,omitempty" jsonschema:"Path of an element in the same file to copy instead of naming a type"`
	Index  *int             `json:"index,omitempty" jsonschema:"Zero-based position under the parent"`
	After  string           `json:"after,omitempty" jsonschema:"Place after this element path"`
	Before string           `json:"before,omitempty" jsonschema:"Place before this element path"`
	Props  []officecmd.Prop `json:"props,omitempty" jsonschema:"Properties of the new element"`
	Save   *bool            `json:"save,omitempty" jsonschema:"true (the default) saves the change in the file; false keeps it on screen in Office without saving, opening a closed file there with its OfficeRoutines pane"`
	RunID  string           `json:"run_id,omitempty" jsonschema:"A unique ID for this change, up to 64 letters, digits, hyphens, or underscores. Repeating a call with the same run_id returns its recorded outcome instead of applying it again; officeroutines_read_batch_run reads it after a lost reply"`
}

type removeRequest struct {
	File  string `json:"file" jsonschema:"Full path of a .xlsx, .docx, or .pptx file, or the alias of a document open in Office with its OfficeRoutines pane. To change a copy, name the copy"`
	Path  string `json:"path" jsonschema:"Path of the element to remove, such as /Sheet1/row[3], /body/p[2], or /slide[2]"`
	Save  *bool  `json:"save,omitempty" jsonschema:"true (the default) saves the change in the file; false keeps it on screen in Office without saving, opening a closed file there with its OfficeRoutines pane"`
	RunID string `json:"run_id,omitempty" jsonschema:"A unique ID for this change, up to 64 letters, digits, hyphens, or underscores. Repeating a call with the same run_id returns its recorded outcome instead of applying it again; officeroutines_read_batch_run reads it after a lost reply"`
}

type moveRequest struct {
	File   string `json:"file" jsonschema:"Full path of a .xlsx, .docx, or .pptx file, or the alias of a document open in Office with its OfficeRoutines pane. To change a copy, name the copy"`
	Path   string `json:"path" jsonschema:"Path of the element to move"`
	To     string `json:"to,omitempty" jsonschema:"New parent path. Omit to reorder under the current parent"`
	Index  *int   `json:"index,omitempty" jsonschema:"Zero-based position under the parent"`
	After  string `json:"after,omitempty" jsonschema:"Place after this element path"`
	Before string `json:"before,omitempty" jsonschema:"Place before this element path"`
	Save   *bool  `json:"save,omitempty" jsonschema:"true (the default) saves the change in the file; false keeps it on screen in Office without saving, opening a closed file there with its OfficeRoutines pane"`
	RunID  string `json:"run_id,omitempty" jsonschema:"A unique ID for this change, up to 64 letters, digits, hyphens, or underscores. Repeating a call with the same run_id returns its recorded outcome instead of applying it again; officeroutines_read_batch_run reads it after a lost reply"`
}

type batchRequest struct {
	File     string              `json:"file" jsonschema:"Full path of a .xlsx, .docx, or .pptx file, or the alias of a document open in Office with its OfficeRoutines pane. To change a copy, name the copy"`
	Commands []officecmd.Command `json:"commands" jsonschema:"Commands to apply in order, all or none"`
	Save     *bool               `json:"save,omitempty" jsonschema:"true (the default) saves the change in the file; false keeps it on screen in Office without saving, opening a closed file there with its OfficeRoutines pane"`
	RunID    string              `json:"run_id,omitempty" jsonschema:"A unique ID for this change, up to 64 letters, digits, hyphens, or underscores. Repeating a call with the same run_id returns its recorded outcome instead of applying it again; officeroutines_read_batch_run reads it after a lost reply"`
}

type createRequest struct {
	File string `json:"file" jsonschema:"Full path of the new .xlsx, .docx, or .pptx file. It must not exist yet"`
}

type saveRequest struct {
	File string `json:"file" jsonschema:"Full path of a .xlsx, .docx, or .pptx file open in Office, or its alias"`
}

type copyRequest struct {
	File string `json:"file" jsonschema:"Full path of the .xlsx, .docx, or .pptx file to copy, or the alias of a document open in Office with its OfficeRoutines pane"`
	To   string `json:"to" jsonschema:"Full path of the new file: the file's own extension for a copy, or .pdf for a PDF. It must not exist yet"`
}

type runRequest struct {
	RunID string `json:"run_id" jsonschema:"The run_id of an earlier change"`
}

type helpRequest struct {
	Format  string `json:"format,omitempty" jsonschema:"docx, xlsx, or pptx. Omit to list the commands"`
	Element string `json:"element,omitempty" jsonschema:"Element type, such as cell, paragraph, or shape. Needs format"`
}

// commandResult is a call's outcome on the wire. Output is the element data an
// item read, or OfficeCLI's confirmation of an edit. A change also carries its
// run ID and status: verified, rolled_back (nothing was changed), failed, or
// unconfirmed (check the document); a failed step counts from 1.
type commandResult struct {
	File       string          `json:"file"`
	Saved      bool            `json:"saved"`
	Live       bool            `json:"live,omitempty"`
	Commands   int             `json:"commands"`
	Results    []commandOutput `json:"results"`
	Note       string          `json:"note,omitempty"`
	RunID      string          `json:"run_id,omitempty"`
	Status     string          `json:"status,omitempty"`
	FailedStep int             `json:"failed_step,omitempty"`
	Message    string          `json:"message,omitempty"`
}

// A description keeps the any-typed fields' schemas objects: a bare true
// schema makes the TypeScript MCP SDK refuse the whole tool list.
type commandOutput struct {
	Index   int    `json:"index"`
	Success bool   `json:"success"`
	Output  any    `json:"output,omitempty" jsonschema:"What the command returned, in OfficeCLI's JSON form"`
	Error   string `json:"error,omitempty"`
}

type createResult struct {
	File    string `json:"file"`
	Created bool   `json:"created"`
}

// helpResult is the command reference: text for the commands or a format's
// elements, OfficeCLI's JSON reference for one element, and the documents open
// in Office with their pane connected.
type helpResult struct {
	Text      string                   `json:"text,omitempty"`
	Reference any                      `json:"reference,omitempty" jsonschema:"OfficeCLI's JSON reference for the element"`
	Documents []liveexcel.LiveDocument `json:"documents,omitempty"`
	Note      string                   `json:"note,omitempty"`
}

func addCommandTools(server *mcp.Server, scope *filescope.Scope, active chan struct{}, excelConnection string, store documentbatch.Store) {
	channels := func() (officecmd.Channels, func()) {
		channels := officecmd.Channels{OfficeCLI: &officecli.Client{}, Open: officecmd.DefaultOpener}
		if excelConnection == "" {
			return channels, func() {}
		}
		live := liveexcel.NewClient(excelConnection)
		channels.Live = live
		return channels, live.Close
	}
	run := func(ctx context.Context, file string, commands []officecmd.Command, save *bool) (*mcp.CallToolResult, commandResult, error) {
		if !officecmd.ReadOnly(commands) {
			// Writes share the slot jobs and recipe replays hold, so two
			// tool calls never change files at the same time.
			select {
			case active <- struct{}{}:
				defer func() { <-active }()
			case <-ctx.Done():
				return nil, commandResult{}, ctx.Err()
			}
		}
		routes, done := channels()
		defer done()
		result, err := officecmd.Dispatch(scope.Context(ctx), routes, officecmd.Request{File: file, Commands: commands, Save: save})
		if err != nil {
			return nil, commandResult{}, err
		}
		return nil, wireResult(result), nil
	}
	// change records a change under its run ID before it runs, so a repeated
	// call or a lost reply finds the outcome instead of applying it again.
	change := func(ctx context.Context, file string, commands []officecmd.Command, save *bool, runID string) (*mcp.CallToolResult, commandResult, error) {
		if err := officecmd.Validate(commands); err != nil {
			return nil, commandResult{}, err
		}
		if officecmd.ReadOnly(commands) {
			return run(ctx, file, commands, save)
		}
		select {
		case active <- struct{}{}:
			defer func() { <-active }()
		case <-ctx.Done():
			return nil, commandResult{}, ctx.Err()
		}
		if runID == "" {
			runID = documentbatch.NewRunID()
		}
		routes, done := channels()
		defer done()
		var result officecmd.Result
		record := struct {
			File     string              `json:"file"`
			Commands []officecmd.Command `json:"commands"`
			Save     *bool               `json:"save,omitempty"`
		}{file, commands, save}
		receipt, err := store.Run(runID, file, record, func() documentbatch.Receipt {
			var err error
			result, err = officecmd.Dispatch(scope.Context(ctx), routes,
				officecmd.Request{File: file, Commands: commands, Save: save, RunID: runID})
			return receiptOf(result, err)
		})
		if err != nil {
			return nil, commandResult{}, err
		}
		wire := wireResult(result)
		wire.File, wire.Saved, wire.Live, wire.Commands = receipt.File, receipt.Saved, receipt.Backend == "live", len(commands)
		wire.RunID, wire.Status, wire.FailedStep = receipt.RunID, receipt.Status, receipt.FailedStep
		if receipt.Status != documentbatch.Verified {
			wire.Message = receipt.Message
		} else if wire.Note == "" {
			wire.Note = receipt.Message
		}
		return &mcp.CallToolResult{IsError: receipt.Status != documentbatch.Verified}, wire, nil
	}
	readOnly := &mcp.ToolAnnotations{ReadOnlyHint: true}
	mcp.AddTool(server, &mcp.Tool{
		Name:        getTool,
		Description: "Read an element of an Excel, Word, or PowerPoint file by path: a cell or range such as /Sheet1/A1:C4, a paragraph such as /body/p[1], or a slide shape such as /slide[1]/shape[1]. Returns its text, type, format, and children. Use officeroutines_query to find paths and officeroutines_help for each element's properties. A file open in Office with its pane is read there, including unsaved changes.",
		Annotations: readOnly, InputSchema: commandSchema[getRequest](),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request getRequest) (*mcp.CallToolResult, commandResult, error) {
		return run(ctx, request.File, []officecmd.Command{{Command: "get", Path: request.Path, Depth: request.Depth}}, nil)
	})
	mcp.AddTool(server, &mcp.Tool{
		Name:        queryTool,
		Description: "Find elements in an Excel, Word, or PowerPoint file with a CSS-like selector, such as paragraph, cell, shape, or paragraph[style=Heading1]. Returns each match's path, type, and text. A file open in Office with its pane is read there, including unsaved changes.",
		Annotations: readOnly, InputSchema: commandSchema[queryRequest](),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request queryRequest) (*mcp.CallToolResult, commandResult, error) {
		return run(ctx, request.File, []officecmd.Command{{Command: "query", Selector: request.Selector}}, nil)
	})
	mcp.AddTool(server, &mcp.Tool{
		Name:        viewTool,
		Description: "Read an Excel, Word, or PowerPoint file as a whole: text (every cell, paragraph, or slide with its path), annotated, outline, stats, or issues. A file open in Office with its pane is read there, including unsaved changes.",
		Annotations: readOnly, InputSchema: commandSchema[viewRequest](),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request viewRequest) (*mcp.CallToolResult, commandResult, error) {
		return run(ctx, request.File, []officecmd.Command{{Command: "view", Mode: request.Mode}}, nil)
	})
	mcp.AddTool(server, &mcp.Tool{
		Name:        setTool,
		Description: "Change properties of one element in an Excel, Word, or PowerPoint file: a cell's value or formula, a paragraph's text or style, a shape's text or fill. Each property gives exactly one of value (text), number, or boolean. Pictures and data load only from saved files in the allowed folders. A file open in Office with its OfficeRoutines pane is changed there; a closed file is changed directly. save (default true) writes the change to the file; save false keeps it on screen only. officeroutines_help lists what each open document's pane can change.",
		InputSchema: commandSchema[setRequest](),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request setRequest) (*mcp.CallToolResult, commandResult, error) {
		return change(ctx, request.File, []officecmd.Command{{Command: "set", Path: request.Path, Props: request.Props}}, request.Save, request.RunID)
	})
	mcp.AddTool(server, &mcp.Tool{
		Name:        addTool,
		Description: "Add an element to an Excel, Word, or PowerPoint file: a row, cell, or sheet; a paragraph or table; a slide or shape. Name its parent and type, or copy an element with from. Position it with one of index, after, or before. A file open in Office with its OfficeRoutines pane is changed there; a closed file is changed directly. save (default true) writes the change to the file; save false keeps it on screen only. officeroutines_help lists what each open document's pane can change.",
		InputSchema: commandSchema[addRequest](),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request addRequest) (*mcp.CallToolResult, commandResult, error) {
		return change(ctx, request.File, []officecmd.Command{{Command: "add", Parent: request.Parent, Type: request.Type,
			From: request.From, Index: request.Index, After: request.After, Before: request.Before, Props: request.Props}}, request.Save, request.RunID)
	})
	mcp.AddTool(server, &mcp.Tool{
		Name:        removeTool,
		Description: "Delete one element from an Excel, Word, or PowerPoint file: a cell, row, or sheet; a paragraph or table; a slide or shape. A file open in Office with its OfficeRoutines pane is changed there; a closed file is changed directly. save (default true) writes the change to the file; save false keeps it on screen only. officeroutines_help lists what each open document's pane can change.",
		Annotations: &mcp.ToolAnnotations{DestructiveHint: jsonschema.Ptr(true)},
		InputSchema: commandSchema[removeRequest](),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request removeRequest) (*mcp.CallToolResult, commandResult, error) {
		return change(ctx, request.File, []officecmd.Command{{Command: "remove", Path: request.Path}}, request.Save, request.RunID)
	})
	mcp.AddTool(server, &mcp.Tool{
		Name:        moveTool,
		Description: "Move one element of an Excel, Word, or PowerPoint file to another position or parent, such as reordering slides or paragraphs. A file open in Office with its OfficeRoutines pane is changed there; a closed file is changed directly. save (default true) writes the change to the file; save false keeps it on screen only. officeroutines_help lists what each open document's pane can change.",
		InputSchema: commandSchema[moveRequest](),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request moveRequest) (*mcp.CallToolResult, commandResult, error) {
		return change(ctx, request.File, []officecmd.Command{{Command: "move", Path: request.Path, To: request.To,
			Index: request.Index, After: request.After, Before: request.Before}}, request.Save, request.RunID)
	})
	mcp.AddTool(server, &mcp.Tool{
		Name:        batchTool,
		Description: "Apply several commands to one Excel, Word, or PowerPoint file in one pass. Each command is get, query, view, set, add, remove, move, or swap with that command's fields. If any command fails, none are applied and the file is unchanged. A file open in Office with its OfficeRoutines pane is changed there; a closed file is changed directly. save (default true) writes the change to the file; save false keeps it on screen only. officeroutines_help lists what each open document's pane can change.",
		InputSchema: commandSchema[batchRequest](),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request batchRequest) (*mcp.CallToolResult, commandResult, error) {
		return change(ctx, request.File, request.Commands, request.Save, request.RunID)
	})
	mcp.AddTool(server, &mcp.Tool{
		Name:        createTool,
		Description: "Create a new, empty Excel, Word, or PowerPoint file at a full path that does not exist yet. The extension (.xlsx, .docx, or .pptx) chooses the kind.",
		InputSchema: commandSchema[createRequest](),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request createRequest) (*mcp.CallToolResult, createResult, error) {
		select {
		case active <- struct{}{}:
			defer func() { <-active }()
		case <-ctx.Done():
			return nil, createResult{}, ctx.Err()
		}
		var client officecli.Client
		path, err := officecmd.Create(scope.Context(ctx), &client, request.File)
		if err != nil {
			return nil, createResult{}, err
		}
		return nil, createResult{File: path, Created: true}, nil
	})
	mcp.AddTool(server, &mcp.Tool{
		Name: helpTool,
		Description: "Look up the document command reference. With no arguments: the commands, and each document open in Office " +
			"with its OfficeRoutines pane, by path and alias, with the commands, paths, selectors, and properties its pane supports. " +
			"With format (docx, xlsx, or pptx): its element types. With format and element: that element's paths, operations, and properties.",
		Annotations: readOnly, InputSchema: commandSchema[helpRequest](),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request helpRequest) (*mcp.CallToolResult, helpResult, error) {
		var client officecli.Client
		var result helpResult
		if request.Element != "" {
			reference, err := client.DocumentHelp(ctx, request.Format, request.Element)
			if err != nil {
				return nil, helpResult{}, err
			}
			if err := json.Unmarshal(reference, &result.Reference); err != nil {
				return nil, helpResult{}, err
			}
			return nil, result, nil
		}
		text, err := officecmd.Help(ctx, &client, request.Format, "")
		if err != nil {
			return nil, helpResult{}, err
		}
		result.Text = text
		if excelConnection != "" && request.Format == "" {
			live := liveexcel.NewClient(excelConnection)
			defer live.Close()
			switch documents, err := live.LiveDocuments(ctx, ""); {
			case err != nil:
				result.Note = "The OfficeRoutines companion did not answer, so open documents are not listed."
			case len(documents) == 0:
				result.Note = "No document open in Office has its OfficeRoutines pane connected."
			default:
				result.Documents = documents
			}
		}
		return nil, result, nil
	})
	mcp.AddTool(server, &mcp.Tool{
		Name:        saveTool,
		Description: "Save a file open in Excel, Word, or PowerPoint, making the changes on screen there durable. A file that is not open has nothing to save.",
		InputSchema: commandSchema[saveRequest](),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request saveRequest) (*mcp.CallToolResult, commandResult, error) {
		select {
		case active <- struct{}{}:
			defer func() { <-active }()
		case <-ctx.Done():
			return nil, commandResult{}, ctx.Err()
		}
		routes, done := channels()
		defer done()
		result, err := officecmd.SaveDocument(scope.Context(ctx), routes, request.File)
		if err != nil {
			return nil, commandResult{}, err
		}
		return nil, commandResult{File: result.File, Saved: result.Saved, Live: result.Live, Note: result.Note}, nil
	})
	mcp.AddTool(server, &mcp.Tool{
		Name: copyTool,
		Description: "Copy an Excel, Word, or PowerPoint file to a new path, or make a PDF of it there. A file open in Office with its " +
			"OfficeRoutines pane is copied as it is on screen, with changes not saved yet, and stays open as it was. A closed file " +
			"is copied as saved; a PDF of a closed file opens it in Office first. The new path ends in the file's own extension, " +
			"or .pdf for a PDF, and a copy never replaces an existing file.",
		InputSchema: commandSchema[copyRequest](),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request copyRequest) (*mcp.CallToolResult, officecmd.CopyResult, error) {
		select {
		case active <- struct{}{}:
			defer func() { <-active }()
		case <-ctx.Done():
			return nil, officecmd.CopyResult{}, ctx.Err()
		}
		routes, done := channels()
		defer done()
		result, err := officecmd.CopyDocument(scope.Context(ctx), routes, request.File, request.To)
		if err != nil {
			return nil, officecmd.CopyResult{}, err
		}
		return nil, result, nil
	})
	mcp.AddTool(server, &mcp.Tool{
		Name: runTool,
		Description: "Look up how an earlier change ended by its run_id: verified, rolled_back (nothing was changed), failed, " +
			"or unconfirmed (check the document), with the file and whether the change was saved. After a lost reply, " +
			"read the outcome here instead of repeating the change.",
		Annotations: readOnly, InputSchema: commandSchema[runRequest](),
	}, func(ctx context.Context, _ *mcp.CallToolRequest, request runRequest) (*mcp.CallToolResult, documentbatch.Receipt, error) {
		receipt, err := store.Read(request.RunID)
		if excelConnection != "" && (err != nil || receipt.Status == documentbatch.Unconfirmed) {
			// The companion keeps its own record of changes to open documents,
			// which outlives a reply this server never received.
			live := liveexcel.NewClient(excelConnection)
			defer live.Close()
			if recorded, liveErr := live.OfficeRun(ctx, request.RunID); liveErr == nil {
				return nil, recorded, nil
			}
		}
		if err != nil {
			return nil, documentbatch.Receipt{}, err
		}
		if receipt.Backend != "live" {
			if _, err := filescope.Destination(scope.Context(ctx), receipt.File); err != nil {
				return nil, documentbatch.Receipt{}, err
			}
		}
		return nil, receipt, nil
	})
}

// wireResult puts a call's results on the wire.
func wireResult(result officecmd.Result) commandResult {
	wire := commandResult{File: result.File, Saved: result.Saved, Live: result.Live, Commands: result.Commands, Note: result.Note}
	for _, item := range result.Results {
		output := commandOutput{Index: item.Index, Success: item.Success, Error: item.Error}
		if len(item.Output) != 0 {
			if err := json.Unmarshal(item.Output, &output.Output); err != nil {
				output.Output = string(item.Output)
			}
		}
		wire.Results = append(wire.Results, output)
	}
	return wire
}

// receiptOf records how a change ended, and on which channel.
func receiptOf(result officecmd.Result, err error) documentbatch.Receipt {
	receipt := documentbatch.Receipt{File: result.File, Backend: "saved", Saved: result.Saved}
	if result.Live {
		receipt.Backend = "live"
	}
	if err == nil {
		receipt.Status, receipt.Message = documentbatch.Verified, result.Note
		return receipt
	}
	var undone *officecmd.Undone
	switch {
	case liveexcel.WriteUnconfirmed(err):
		receipt.Status, receipt.Backend = documentbatch.Unconfirmed, "live"
	case errors.As(err, &undone):
		receipt.Status, receipt.FailedStep = documentbatch.RolledBack, undone.Step
	default:
		receipt.Status = documentbatch.Failed
	}
	receipt.Message = err.Error()
	return receipt
}

// commandSchema derives a tool's input schema and makes it closed and
// bounded: every pointer field has one JSON type, every string a length
// limit, and every list a size limit.
func commandSchema[T any]() *jsonschema.Schema {
	schema, err := jsonschema.For[T](nil)
	if err != nil {
		panic(err)
	}
	tightenCommandSchema(schema)
	return schema
}

func tightenCommandSchema(schema *jsonschema.Schema) {
	for name, field := range schema.Properties {
		switch name {
		case "file":
			field.MinLength, field.MaxLength = jsonschema.Ptr(1), jsonschema.Ptr(officecmd.MaxPathLength)
		case "path", "parent", "type", "selector", "from", "to", "path2", "after", "before":
			field.MaxLength = jsonschema.Ptr(officecmd.MaxPathLength)
		case "index":
			field.Type, field.Types = "integer", nil
			field.Minimum = jsonschema.Ptr(0.0)
		case "depth":
			field.Type, field.Types = "integer", nil
			field.Minimum, field.Maximum = jsonschema.Ptr(0.0), jsonschema.Ptr(float64(officecmd.MaxDepth))
		case "save":
			field.Type, field.Types = "boolean", nil
		case "run_id":
			field.Pattern, field.MaxLength = runIDPattern, jsonschema.Ptr(64)
		case "mode":
			field.Enum = []any{"text", "annotated", "outline", "stats", "issues"}
		case "format":
			field.Enum = []any{"docx", "xlsx", "pptx"}
		case "element":
			field.MaxLength = jsonschema.Ptr(41)
		case "command":
			field.Enum = []any{"get", "query", "view", "set", "add", "remove", "move", "swap"}
		case "props":
			field.Type, field.Types = "array", nil
			field.MaxItems = jsonschema.Ptr(officecmd.MaxProps)
			props := field.Items.Properties
			props["name"].MinLength, props["name"].MaxLength = jsonschema.Ptr(1), jsonschema.Ptr(128)
			for prop, kind := range map[string]string{"value": "string", "number": "number", "boolean": "boolean"} {
				props[prop].Type, props[prop].Types = kind, nil
			}
			props["value"].MaxLength = jsonschema.Ptr(officecmd.MaxTextLength)
		case "commands":
			field.Type, field.Types = "array", nil
			field.MinItems, field.MaxItems = jsonschema.Ptr(1), jsonschema.Ptr(officecmd.MaxCommands)
			tightenCommandSchema(field.Items)
		}
	}
}

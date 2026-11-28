package liveexcel

// Live document commands. The same commands ofrt runs on saved files through
// OfficeCLI (get, query, view, set, add, remove, move, swap) are applied to a
// document open in Office through its OfficeRoutines pane.
//
// The companion makes every call a transaction. The pane applies the commands
// in order and reports, for each one it applied, how to undo it. When a command
// fails, the companion sends those undo steps back in reverse, so the document
// is as it was; when an undo step cannot be applied either, the outcome is
// reported as uncertain. Changes stay on screen unless the caller asks for a
// save, which is a separate step taken only after every command succeeded.

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"net/http"
	"path/filepath"
	"slices"
	"strings"

	"officeroutines/internal/documentbatch"
	"officeroutines/internal/officecli"
	"officeroutines/internal/officecmd"
	"officeroutines/internal/ooxml"
)

// officeRequest is the client's call: commands for one connected document,
// and whether to save it afterwards. A request with no commands only saves.
type officeRequest struct {
	Document string              `json:"document"`
	Commands []officecmd.Command `json:"commands,omitempty"`
	Save     bool                `json:"save,omitempty"`
	RunID    string              `json:"run_id,omitempty"`
}

type officeRunRequest struct {
	RunID string `json:"run_id"`
}

// officeFrame is a command to the pane: commands to apply, undo steps to
// apply, or cleanup to finish a transaction that succeeded.
type officeFrame struct {
	Commands []officecmd.Command `json:"commands,omitempty"`
	Undo     []json.RawMessage   `json:"undo,omitempty"`
	Commit   []json.RawMessage   `json:"commit,omitempty"`
	// Format is what an export hands over: the document, or a PDF of it.
	Format string `json:"format,omitempty"`
}

// officeReply is the pane's report on an office frame. Undo has one entry for
// each command applied, in the order applied. Failed is the index of the
// command that could not be applied; the commands after it were not tried.
type officeReply struct {
	Results []officecli.CommandResult `json:"results,omitempty"`
	Undo    []json.RawMessage         `json:"undo,omitempty"`
	Commit  []json.RawMessage         `json:"commit,omitempty"`
	Failed  *int                      `json:"failed,omitempty"`
	Message string                    `json:"message,omitempty"`
	Saved   bool                      `json:"saved,omitempty"`
}

func (s *service) office(w http.ResponseWriter, r *http.Request) {
	var request officeRequest
	if err := decodeRequest(w, r, &request, maxFrameBytes-1024); err != nil {
		replyError(w, err)
		return
	}
	if request.RunID == "" {
		result, err := s.workbooks.office(r.Context(), request)
		if err != nil {
			replyError(w, err)
			return
		}
		_ = json.NewEncoder(w).Encode(result)
		return
	}
	// The companion keeps its own record of a named change, so its outcome
	// survives a reply lost on the way back to the MCP server.
	var result frame
	var failure error
	ran := false
	_, err := s.officeRuns().Run(request.RunID, request.Document, request, func() documentbatch.Receipt {
		ran = true
		result, failure = s.workbooks.office(r.Context(), request)
		return officeReceipt(result, failure)
	})
	switch {
	case err != nil:
		replyError(w, err)
	case !ran:
		replyError(w, fmt.Errorf("run ID %q was already used; read its outcome with officeroutines_read_batch_run", request.RunID))
	case failure != nil:
		replyError(w, failure)
	default:
		_ = json.NewEncoder(w).Encode(result)
	}
}

// officeReceipt records how a change to an open document ended.
func officeReceipt(result frame, err error) documentbatch.Receipt {
	receipt := documentbatch.Receipt{Backend: "live"}
	if err == nil {
		receipt.Status = documentbatch.Verified
		if result.Office != nil {
			receipt.Saved, receipt.Message = result.Office.Saved, result.Office.Message
		}
		return receipt
	}
	var undone *officecmd.Undone
	switch {
	case WriteUnconfirmed(err):
		receipt.Status = documentbatch.Unconfirmed
	case errors.As(err, &undone):
		receipt.Status, receipt.FailedStep = documentbatch.RolledBack, undone.Step
	default:
		receipt.Status = documentbatch.Failed
	}
	receipt.Message = err.Error()
	return receipt
}

// officeRuns keeps the companion's records apart from the MCP server's, which
// may share the recipe library.
func (s *service) officeRuns() documentbatch.Store {
	return documentbatch.Store{Directory: filepath.Join(s.workbooks.library.BatchRunsDirectory(), "office"), Instance: s.workbooks.instance}
}

func (s *service) officeRun(w http.ResponseWriter, r *http.Request) {
	var request officeRunRequest
	if err := decodeRequest(w, r, &request, 4096); err != nil {
		replyError(w, err)
		return
	}
	receipt, err := s.officeRuns().Read(request.RunID)
	if err != nil {
		replyError(w, err)
		return
	}
	_ = json.NewEncoder(w).Encode(frame{Type: "done", BatchReceipt: &receipt})
}

func (h *hub) office(ctx context.Context, request officeRequest) (frame, error) {
	if len(request.Commands) > officecmd.MaxCommands || len(request.Commands) == 0 && !request.Save {
		return frame{}, fmt.Errorf("send between 1 and %d commands, or ask for a save", officecmd.MaxCommands)
	}
	if err := officecmd.Validate(request.Commands); err != nil {
		return frame{}, err
	}
	document := request.Document
	p, err := h.lookup(document)
	if err != nil {
		return frame{}, err
	}
	if !p.officeCommands {
		return frame{}, fmt.Errorf("the OfficeRoutines pane open with %s is an older version. Close the pane and open it again, then try again", filepath.Base(document))
	}
	if ext := strings.ToLower(filepath.Ext(document)); ext != "" && ext != p.app.Extension() {
		return frame{}, fmt.Errorf("%s is connected as a %s document", filepath.Base(document), p.app)
	}
	if encoded, err := json.Marshal(request.Commands); err != nil || len(encoded) > maxFrameBytes-4096 {
		return frame{}, fmt.Errorf("the live commands exceed the request limit")
	}
	readOnly := officecmd.ReadOnly(request.Commands)
	result := &officeReply{}
	if len(request.Commands) != 0 {
		reply, err := h.run(ctx, document, command{Type: "office", Office: &officeFrame{Commands: request.Commands}}, nil)
		if err != nil {
			return frame{}, err
		}
		if reply.Office == nil || len(reply.Office.Undo) > len(reply.Office.Results) {
			return frame{}, lostReply(document, !readOnly, fmt.Errorf("the pane returned an incomplete command report"))
		}
		result = reply.Office
		if result.Failed != nil {
			return frame{}, h.rollBack(ctx, document, result)
		}
		if len(result.Results) != len(request.Commands) {
			return frame{}, lostReply(document, !readOnly, fmt.Errorf("the pane reported %d of %d commands", len(result.Results), len(request.Commands)))
		}
		if len(result.Commit) != 0 {
			// The changes are applied; the cleanup only removes what the pane kept
			// so it could undo them, such as a copy of a deleted sheet.
			if _, err := h.run(ctx, document, command{Type: "office-commit", Office: &officeFrame{Commit: result.Commit}}, nil); err != nil {
				result.Message = "The changes were applied, but OfficeRoutines could not remove the copies it kept to undo them."
			}
		}
	}
	if request.Save && (!readOnly || len(request.Commands) == 0) {
		var err error
		if p.app == ooxml.SlidesApp {
			// PowerPoint add-ins cannot save, so the companion asks PowerPoint.
			err = saveInDesktopApp(ctx, p.app, p.file)
		} else {
			_, err = h.run(ctx, document, command{Type: "office-save"}, nil)
		}
		if err != nil {
			return frame{}, fmt.Errorf("the changes are on screen in %s but were not saved: %w", filepath.Base(document), err)
		}
		result.Saved = true
	}
	return frame{Type: "done", Binding: p.binding, Office: result}, nil
}

// rollBack undoes the commands a failed transaction applied, newest first.
func (h *hub) rollBack(ctx context.Context, document string, result *officeReply) error {
	failed := *result.Failed
	reason := result.Message
	if reason == "" {
		reason = "the command could not be applied"
	}
	if len(result.Undo) != 0 {
		undo := slices.Clone(result.Undo)
		slices.Reverse(undo)
		if _, err := h.run(ctx, document, command{Type: "office-undo", Office: &officeFrame{Undo: undo}}, nil); err != nil {
			return &unverifiedWrite{workbook: document, cause: fmt.Errorf(
				"command %d failed (%s) and the earlier changes could not all be undone; check the document before retrying: %w",
				failed+1, reason, err)}
		}
	}
	return &officecmd.Undone{Step: failed + 1, Err: fmt.Errorf("command %d: %s (nothing was changed)", failed+1, reason)}
}

// Office applies commands to a connected document as one transaction, and
// saves it when save is true. With no commands it only saves. A non-empty
// runID has the companion record the outcome under it.
func (c *Client) Office(ctx context.Context, document string, commands []officecmd.Command, save bool, runID string) (officecmd.Result, error) {
	reply, err := c.call(ctx, "office", officeRequest{Document: document, Commands: commands, Save: save, RunID: runID}, nil)
	if err != nil {
		return officecmd.Result{}, err
	}
	result := officecmd.Result{File: document, Commands: len(commands), Live: true}
	if reply.Office != nil {
		result.Results = reply.Office.Results
		result.Saved = reply.Office.Saved
		result.Note = reply.Office.Message
	}
	return result, nil
}

// OfficeRun returns the companion's record of a change made with a run ID.
func (c *Client) OfficeRun(ctx context.Context, id string) (documentbatch.Receipt, error) {
	reply, err := c.call(ctx, "office-run", officeRunRequest{RunID: id}, nil)
	if err != nil {
		return documentbatch.Receipt{}, err
	}
	return *reply.BatchReceipt, nil
}

// Connected reports the connected document at path, if its pane is connected.
func (c *Client) Connected(ctx context.Context, path string) (officecmd.OpenDocument, bool, error) {
	documents, err := c.LiveDocuments(ctx, "")
	if err != nil {
		return officecmd.OpenDocument{}, false, err
	}
	for _, document := range documents {
		// A document is named by its path, or by the alias its pane registered.
		if filepath.IsAbs(path) && sameFile(document.File, path) || !filepath.IsAbs(path) && (document.Alias == path || document.File == path) {
			return officecmd.OpenDocument{Path: document.File, App: string(document.App)}, true, nil
		}
	}
	return officecmd.OpenDocument{}, false, nil
}

// SameName reports a connected document with path's file name at another path:
// Office opens one file of a given name at a time.
func (c *Client) SameName(ctx context.Context, path string) (string, error) {
	documents, err := c.LiveDocuments(ctx, "")
	if err != nil {
		return "", err
	}
	for _, document := range documents {
		if filepath.IsAbs(document.File) && !sameFile(document.File, path) &&
			strings.EqualFold(filepath.Base(document.File), filepath.Base(path)) {
			return document.File, nil
		}
	}
	return "", nil
}

func sameFile(a, b string) bool {
	if a == b {
		return true
	}
	ca, errA := filepath.EvalSymlinks(a)
	cb, errB := filepath.EvalSymlinks(b)
	return errA == nil && errB == nil && ca == cb
}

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
	"fmt"
	"net/http"
	"path/filepath"
	"slices"
	"strings"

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
}

// officeFrame is a command to the pane: commands to apply, undo steps to
// apply, or cleanup to finish a transaction that succeeded.
type officeFrame struct {
	Commands []officecmd.Command `json:"commands,omitempty"`
	Undo     []json.RawMessage   `json:"undo,omitempty"`
	Commit   []json.RawMessage   `json:"commit,omitempty"`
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

// ConnectedDocument is a document whose pane is connected to the companion.
type ConnectedDocument struct {
	Document string    `json:"document"`
	App      ooxml.App `json:"app"`
	Alias    string    `json:"alias,omitempty"`
}

func (s *service) office(w http.ResponseWriter, r *http.Request) {
	var request officeRequest
	if err := decodeRequest(w, r, &request, maxFrameBytes-1024); err != nil {
		replyError(w, err)
		return
	}
	result, err := s.workbooks.office(r.Context(), request)
	if err != nil {
		replyError(w, err)
		return
	}
	_ = json.NewEncoder(w).Encode(result)
}

func (s *service) documents(w http.ResponseWriter, r *http.Request) {
	var request struct{}
	if err := decodeRequest(w, r, &request, 1024); err != nil {
		replyError(w, err)
		return
	}
	_ = json.NewEncoder(w).Encode(frame{Type: "done", Binding: "documents", Documents: s.workbooks.documents()})
}

// documents lists the connected documents, sorted by path.
func (h *hub) documents() []ConnectedDocument {
	h.mu.Lock()
	defer h.mu.Unlock()
	listed := make([]ConnectedDocument, 0, len(h.peers))
	for path, p := range h.peers {
		if p.revoked.Load() || strings.HasPrefix(path, "session:") {
			continue
		}
		select {
		case <-p.ready:
		default:
			continue
		}
		listed = append(listed, ConnectedDocument{Document: path, App: p.app, Alias: p.alias})
	}
	slices.SortFunc(listed, func(a, b ConnectedDocument) int { return strings.Compare(a.Document, b.Document) })
	return listed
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
			err = saveInDesktopApp(ctx, p.app, h.pathOf(p, document))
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

// pathOf is the file path a connected pane registered with.
func (h *hub) pathOf(p *peer, fallback string) string {
	h.mu.Lock()
	defer h.mu.Unlock()
	for path, candidate := range h.peers {
		if candidate == p {
			return path
		}
	}
	return fallback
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
	return fmt.Errorf("command %d: %s (nothing was changed)", failed+1, reason)
}

// Office applies commands to a connected document as one transaction, and
// saves it when save is true. With no commands it only saves.
func (c *Client) Office(ctx context.Context, document string, commands []officecmd.Command, save bool) (officecmd.Result, error) {
	reply, err := c.call(ctx, "office", officeRequest{Document: document, Commands: commands, Save: save}, nil)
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

// Documents lists the documents whose panes are connected.
func (c *Client) Documents(ctx context.Context) ([]ConnectedDocument, error) {
	reply, err := c.call(ctx, "documents", struct{}{}, nil)
	return reply.Documents, err
}

// Connected reports the connected document at path, if its pane is connected.
func (c *Client) Connected(ctx context.Context, path string) (officecmd.OpenDocument, bool, error) {
	documents, err := c.Documents(ctx)
	if err != nil {
		return officecmd.OpenDocument{}, false, err
	}
	for _, document := range documents {
		if sameFile(document.Document, path) {
			return officecmd.OpenDocument{Path: document.Document, App: string(document.App)}, true, nil
		}
	}
	return officecmd.OpenDocument{}, false, nil
}

// SameName reports a connected document with path's file name at another path:
// Office opens one file of a given name at a time.
func (c *Client) SameName(ctx context.Context, path string) (string, error) {
	documents, err := c.Documents(ctx)
	if err != nil {
		return "", err
	}
	for _, document := range documents {
		if !sameFile(document.Document, path) && strings.EqualFold(filepath.Base(document.Document), filepath.Base(path)) {
			return document.Document, nil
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

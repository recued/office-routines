package liveexcel

import (
	"context"
	"encoding/json"
	"fmt"
	"net/http"
	"strings"

	"officeroutines/internal/ooxml"
)

type textRequest struct {
	Document string           `json:"document,omitempty"`
	App      ooxml.App        `json:"app"`
	Edits    []ooxml.TextEdit `json:"edits"`
	Preview  bool             `json:"preview,omitempty"`
}

func (s *service) documentText(w http.ResponseWriter, r *http.Request) {
	var request textRequest
	if err := decodeRequest(w, r, &request, maxFrameBytes-1024); err != nil {
		replyError(w, err)
		return
	}
	result, err := s.workbooks.editText(r.Context(), request)
	if err != nil {
		replyError(w, err)
		return
	}
	_ = json.NewEncoder(w).Encode(result)
}

func (h *hub) editText(ctx context.Context, request textRequest) (frame, error) {
	if request.App != ooxml.WordApp && request.App != ooxml.SlidesApp ||
		len(request.Edits) == 0 || len(request.Edits) > ooxml.MaxTextTargets {
		return frame{}, fmt.Errorf("choose named text edits for Word or PowerPoint")
	}
	seen := make(map[string]bool)
	for _, edit := range request.Edits {
		if seen[edit.Target] || strings.TrimSpace(edit.Target) == "" ||
			!ooxml.ValidOfficeText(edit.Target) || !ooxml.ValidOfficeText(edit.Value) {
			return frame{}, fmt.Errorf("every live text change needs a unique target and a single-line value")
		}
		seen[edit.Target] = true
	}
	document := request.Document
	request.Document = ""
	if encoded, err := json.Marshal(request); err != nil || len(encoded) > maxFrameBytes-1024 {
		return frame{}, fmt.Errorf("the live edit exceeds the request limit")
	}
	reply, err := h.run(ctx, document, command{Type: "document-text", Text: &request}, nil)
	if err != nil {
		return frame{}, err
	}
	if len(reply.Text) != len(request.Edits) {
		return frame{}, lostReply(document, !request.Preview, fmt.Errorf("the pane returned an incomplete text receipt"))
	}
	for i, edit := range request.Edits {
		if reply.Text[i].Target != edit.Target || reply.Text[i].After != edit.Value || !ooxml.ValidOfficeText(reply.Text[i].Before) {
			return frame{}, lostReply(document, !request.Preview, fmt.Errorf("the pane returned different text targets or values"))
		}
	}
	return reply, nil
}

func (c *Client) EditText(ctx context.Context, document string, app ooxml.App, edits []ooxml.TextEdit, preview bool) ([]ooxml.TextChange, error) {
	result, err := c.call(ctx, "document-text", textRequest{Document: document, App: app, Edits: edits, Preview: preview}, nil)
	return result.Text, err
}

func (live paneReplay) EditText(ctx context.Context, document string, app ooxml.App, edits []ooxml.TextEdit, preview bool) ([]ooxml.TextChange, error) {
	result, err := live.hub.editText(ctx, textRequest{Document: document, App: app, Edits: edits, Preview: preview})
	return result.Text, err
}

package liveexcel

import (
	"context"
	"encoding/json"
	"fmt"
	"net/http"
	"slices"
	"strings"

	"officeroutines/internal/documentbatch"
	"officeroutines/internal/ooxml"
)

type liveDocumentsRequest struct {
	File string `json:"file,omitempty"`
}

type LiveDocument struct {
	File       string    `json:"file"`
	Alias      string    `json:"alias,omitempty"`
	App        ooxml.App `json:"app"`
	Format     string    `json:"format"`
	Commands   []string  `json:"commands"`
	ViewModes  []string  `json:"view_modes,omitempty"`
	Selectors  []string  `json:"selectors,omitempty"`
	GetPath    string    `json:"get_path,omitempty"`
	Property   string    `json:"set_property,omitempty"`
	ValueTypes []string  `json:"value_types,omitempty"`
	Note       string    `json:"note,omitempty"`
}

func (p *peer) connected() bool {
	if p.revoked.Load() {
		return false
	}
	select {
	case <-p.closed:
		return false
	default:
	}
	select {
	case <-p.ready:
		return true
	default:
		return false
	}
}

func (p *peer) validateDocumentBatch(request documentbatch.Request) error {
	if err := request.ValidateLive(p.app); err != nil {
		return err
	}
	if !p.documentTools && p.app != ooxml.Excel {
		return fmt.Errorf("update this OfficeRoutines pane to use live document tools")
	}
	for _, cmd := range request.Commands {
		if cmd.IsOverview() && !p.documentTools {
			return fmt.Errorf("update this OfficeRoutines pane to use live document discovery")
		}
		if !cmd.IsOverview() && p.app == ooxml.Excel && p.documentTools && !p.cellValues {
			return fmt.Errorf("live cell reads and writes require ExcelApi 1.16")
		}
	}
	return nil
}

// describe is called with the hub lock held so aliases have a consistent value.
func (p *peer) describe() LiveDocument {
	file := p.file
	if strings.HasPrefix(file, "session:") && p.alias != "" {
		file = p.alias
	}
	doc := LiveDocument{File: file, Alias: p.alias, App: p.app,
		Format: strings.TrimPrefix(p.app.Extension(), "."), Commands: []string{}}
	if p.documentTools {
		doc.Commands = append(doc.Commands, "get", "view", "query", "batch")
		doc.ViewModes = []string{"outline"}
		doc.Selectors = documentbatch.LiveSelectors(p.app)
	}
	switch p.app {
	case ooxml.Excel:
		if !p.documentTools {
			doc.Commands = []string{"get", "set", "batch"}
		}
		if p.cellValues || !p.documentTools {
			if p.documentTools {
				doc.Commands = append(doc.Commands, "set")
			}
			doc.GetPath = "/Sheet1/A1:B4"
			doc.Property, doc.ValueTypes = "value", []string{"value", "number", "boolean"}
		}
		if !p.documentTools || !p.cellValues {
			doc.Note = "Range reads and writes require ExcelApi 1.16."
		}
	case ooxml.WordApp, ooxml.SlidesApp:
		if !p.documentTools {
			doc.Note = "Update the OfficeRoutines pane to use live document tools."
			break
		}
		doc.Commands = append(doc.Commands, "set")
		doc.GetPath = "/fields/Customer%20Name"
		doc.Property, doc.ValueTypes = "text", []string{"value"}
		doc.ViewModes = append(doc.ViewModes, "text")
	}
	return doc
}

func (h *hub) documents(file string) ([]LiveDocument, error) {
	var chosen *peer
	if file != "" {
		var err error
		chosen, err = h.lookup(file)
		if err != nil {
			return nil, err
		}
	}
	h.mu.Lock()
	defer h.mu.Unlock()
	documents := make([]LiveDocument, 0, len(h.peers))
	for _, p := range h.peers {
		if (chosen == nil || chosen == p) && p.connected() {
			documents = append(documents, p.describe())
		}
	}
	if chosen != nil && len(documents) == 0 {
		return nil, fmt.Errorf("live document %q is disconnected; connect its OfficeRoutines pane", file)
	}
	slices.SortFunc(documents, func(a, b LiveDocument) int { return strings.Compare(a.File, b.File) })
	return documents, nil
}

func (s *service) liveDocuments(w http.ResponseWriter, r *http.Request) {
	var request liveDocumentsRequest
	if err := decodeRequest(w, r, &request, 8192); err != nil {
		replyError(w, err)
		return
	}
	documents, err := s.workbooks.documents(request.File)
	if err != nil {
		replyError(w, err)
		return
	}
	_ = json.NewEncoder(w).Encode(frame{Type: "done", LiveDocuments: &documents})
}

func (c *Client) LiveDocuments(ctx context.Context, file string) ([]LiveDocument, error) {
	reply, err := c.call(ctx, "live-documents", liveDocumentsRequest{File: file}, nil)
	if err != nil {
		return nil, err
	}
	return *reply.LiveDocuments, nil
}

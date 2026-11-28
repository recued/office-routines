package liveexcel

import (
	"context"
	"encoding/json"
	"fmt"
	"net/http"
	"slices"
	"strings"

	"officeroutines/internal/ooxml"
)

type liveDocumentsRequest struct {
	File string `json:"file,omitempty"`
}

// LiveDocument is a document whose OfficeRoutines pane is connected, with what
// its pane can do there: the commands, example paths, selectors, view modes,
// and the properties a set or add can write.
type LiveDocument struct {
	File       string    `json:"file"`
	Alias      string    `json:"alias,omitempty"`
	App        ooxml.App `json:"app"`
	Format     string    `json:"format"`
	Commands   []string  `json:"commands"`
	Paths      []string  `json:"paths,omitempty"`
	Selectors  []string  `json:"selectors,omitempty"`
	ViewModes  []string  `json:"view_modes,omitempty"`
	Properties []string  `json:"properties,omitempty"`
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

// describe is called with the hub lock held so aliases have a consistent value.
func (p *peer) describe() LiveDocument {
	file := p.file
	if strings.HasPrefix(file, "session:") && p.alias != "" {
		file = p.alias
	}
	doc := LiveDocument{File: file, Alias: p.alias, App: p.app,
		Format: strings.TrimPrefix(p.app.Extension(), "."), Commands: []string{}}
	if !p.officeCommands {
		doc.Note = "Close this document's OfficeRoutines pane and open it again to run document commands in it."
		return doc
	}
	doc.ViewModes = []string{"text", "outline"}
	switch p.app {
	case ooxml.Excel:
		doc.Commands = []string{"get", "query", "view", "set", "add", "remove", "move", "swap"}
		doc.Paths = []string{"/", "/Sheet1", "/Sheet1/A1:C4", "/Sheet1/row[3]"}
		doc.Selectors = []string{"sheet", "table", "table[name=Sales]"}
		doc.Properties = []string{"value", "formula", "numberformat", "bold", "italic", "font.color", "fill", "name"}
		if !p.cellValues {
			doc.Note = "This Excel version may store text that looks like a number as a number; Excel with ExcelApi 1.16 keeps it as text."
		}
	case ooxml.WordApp:
		doc.Commands = []string{"get", "query", "view", "set", "add", "remove"}
		doc.Paths = []string{"/body", "/body/p[1]", "/fields/Customer%20Name"}
		doc.Selectors = []string{"paragraph", "field", "field[name=Customer Name]"}
		doc.Properties = []string{"text", "style"}
		doc.Note = "Changes need Track Changes off. /fields/<name> names a plain-text content control by its tag."
	case ooxml.SlidesApp:
		doc.Commands = []string{"get", "query", "view", "set", "add", "remove"}
		doc.Paths = []string{"/", "/slide[1]", "/slide[1]/shape[1]", "/fields/Title"}
		doc.Selectors = []string{"slide", "shape", "shape[name=Title]"}
		doc.Properties = []string{"text", "left", "top", "width", "height", "fill"}
		doc.Note = "/fields/<name> names a uniquely named shape with text."
		if !p.slideCopies {
			doc.Note += " Removing a slide or a shape needs PowerPointApi 1.8 (PowerPoint 16.96 or later on a Mac, 2504 or later on Windows)," +
				" so this PowerPoint refuses it. Close the presentation to remove one from the saved file."
		}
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

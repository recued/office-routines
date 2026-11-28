package liveexcel

import (
	"context"
	"encoding/json"
	"encoding/xml"
	"io/fs"
	"net/http"
	"strings"

	"officeroutines/internal/ooxml"
)

// manifestFiles names the add-in manifest beside the pane for each app, as
// the Mac and Windows installs keep them.
var manifestFiles = map[ooxml.App]string{
	ooxml.Excel:     "manifest.xml",
	ooxml.WordApp:   "word-manifest.xml",
	ooxml.SlidesApp: "powerpoint-manifest.xml",
}

// taskPanes reports the add-in each app loads this companion's pane from,
// so a closed file can be made to open with it.
func (s *service) taskPanes(w http.ResponseWriter, r *http.Request) {
	var request struct{}
	if err := decodeRequest(w, r, &request, 1024); err != nil {
		replyError(w, err)
		return
	}
	panes := map[ooxml.App]ooxml.TaskPane{}
	for app, name := range manifestFiles {
		if pane, ok := readManifest(s.assets, name); ok {
			panes[app] = pane
		}
	}
	_ = json.NewEncoder(w).Encode(frame{Type: "done", TaskPanes: &panes})
}

func readManifest(assets fs.FS, name string) (ooxml.TaskPane, bool) {
	if assets == nil {
		return ooxml.TaskPane{}, false
	}
	content, err := fs.ReadFile(assets, name)
	if err != nil || len(content) > 1<<20 {
		return ooxml.TaskPane{}, false
	}
	var manifest struct {
		ID      string `xml:"Id"`
		Version string `xml:"Version"`
	}
	if xml.Unmarshal(content, &manifest) != nil {
		return ooxml.TaskPane{}, false
	}
	pane := ooxml.TaskPane{ID: strings.TrimSpace(manifest.ID), Version: strings.TrimSpace(manifest.Version)}
	return pane, pane.ID != "" && pane.Version != ""
}

// TaskPane reports the add-in this companion's pane comes from in the app
// that opens path. A companion from before task panes cannot say.
func (c *Client) TaskPane(ctx context.Context, path string) (ooxml.TaskPane, bool, error) {
	app, ok := ooxml.AppFor(path)
	if !ok {
		return ooxml.TaskPane{}, false, nil
	}
	reply, err := c.call(ctx, "task-panes", struct{}{}, nil)
	if err != nil {
		return ooxml.TaskPane{}, false, err
	}
	pane, ok := (*reply.TaskPanes)[app]
	return pane, ok, nil
}

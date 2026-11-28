package liveexcel

import (
	"context"
	"fmt"
	"net/http"
	"path/filepath"
)

type exportRequest struct {
	Document string `json:"document"`
	Format   string `json:"format"`
}

// exportSummary is how much of a file an export handed over.
type exportSummary struct {
	Bytes  int64 `json:"bytes"`
	Slices int   `json:"slices"`
}

// officeExport streams a document open with its pane, slice by slice: the
// document as Office holds it, unsaved changes included, or a PDF of it that
// Office renders.
func (s *service) officeExport(w http.ResponseWriter, r *http.Request) {
	var request exportRequest
	if err := decodeRequest(w, r, &request, 8192); err != nil {
		replyError(w, err)
		return
	}
	if request.Format != "document" && request.Format != "pdf" {
		replyError(w, fmt.Errorf("an export hands over the document or a pdf"))
		return
	}
	p, err := s.workbooks.lookup(request.Document)
	if err != nil {
		replyError(w, err)
		return
	}
	if !p.officeCommands {
		replyError(w, fmt.Errorf("the OfficeRoutines pane open with %s is an older version. Close the pane and open it again, then try again",
			filepath.Base(request.Document)))
		return
	}
	s.run(w, r, request.Document, command{Type: "office-export", Office: &officeFrame{Format: request.Format}})
}

// Export streams a document open in Office with its pane to write, slice by
// slice in order: the document as Office holds it, unsaved changes included,
// or a PDF that Office renders. It returns the number of bytes written.
func (c *Client) Export(ctx context.Context, document, format string, write func([]byte) error) (int64, error) {
	next, count := 0, 0
	var written int64
	reply, err := c.exchange(ctx, "office-export", exportRequest{Document: document, Format: format}, func(message frame) error {
		if message.Type != "export" || message.SliceIndex != next || message.SliceCount < 1 ||
			(count != 0 && message.SliceCount != count) || next >= message.SliceCount {
			return fmt.Errorf("the OfficeRoutines pane handed over the file out of order")
		}
		count = message.SliceCount
		next++
		written += int64(len(message.Data))
		return write(message.Data)
	})
	if err != nil {
		return 0, err
	}
	if next != count || count == 0 || reply.Export.Slices != count || reply.Export.Bytes != written {
		return 0, fmt.Errorf("the OfficeRoutines pane handed over %d of %d parts of the file", next, reply.Export.Slices)
	}
	return written, nil
}

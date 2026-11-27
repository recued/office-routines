package liveexcel

import (
	"context"
	"encoding/json"
	"fmt"
	"time"

	"github.com/coder/websocket/wsjson"

	"officeroutines/internal/ooxml"
)

func (h *hub) handleWorkbookJob(p *peer, workbook, id string, payload json.RawMessage) {
	respond := func(reply any, err error) {
		message := frame{Type: "workbook-job", ID: id}
		if err == nil {
			message.Job, err = json.Marshal(reply)
			if len(message.Job) > maxFrameBytes-512 {
				message.Job = nil
				err = fmt.Errorf("the preview exceeds the Excel pane limit; narrow the input")
			}
		}
		if err != nil {
			message.Message = err.Error()
		}
		ctx, cancel := context.WithTimeout(h.ctx, 5*time.Second)
		defer cancel()
		if err := wsjson.Write(ctx, p.conn, message); err != nil {
			_ = p.conn.CloseNow()
		}
	}
	if p.app == ooxml.Excel && h.workbookJob == nil || p.app != ooxml.Excel && h.documentJob == nil {
		respond(nil, fmt.Errorf("this companion does not provide jobs for %s", p.app))
		return
	}
	select {
	case h.recipeSlot <- struct{}{}:
	default:
		respond(nil, fmt.Errorf("another workbook or recipe request is running"))
		return
	}
	go func() {
		ctx, cancel := context.WithTimeout(h.ctx, 10*time.Minute)
		defer cancel()
		go func() {
			select {
			case <-p.closed:
				cancel()
			case <-ctx.Done():
			}
		}()
		reply, err := h.runWorkbookJob(ctx, p, workbook, payload)
		<-h.recipeSlot
		respond(reply, err)
	}()
}

func (h *hub) runWorkbookJob(ctx context.Context, p *peer, workbook string, payload json.RawMessage) (any, error) {
	if p.revoked.Load() {
		return nil, fmt.Errorf("Excel enrollment was revoked")
	}
	var request struct{ Action string }
	if err := json.Unmarshal(payload, &request); err != nil {
		return nil, err
	}
	switch request.Action {
	case "open-desktop":
		if h.openDesktop == nil {
			return nil, fmt.Errorf("the companion has no desktop app configured")
		}
		launchCtx, cancel := context.WithTimeout(ctx, 10*time.Second)
		defer cancel()
		return nil, h.openDesktop(launchCtx)
	case "pick-source", "pick-workbook", "pick-data", "pick-job", "save-job-path", "save-report-path", "save-review-path", "save-review-list-path", "save-document-output", "save-deck-path":
		// Each action maps to a fixed accessory-mode dialog.
		return h.pickFiles(ctx, p, "--"+request.Action)
	default:
		if p.app != ooxml.Excel {
			return h.documentJob(ctx, p.app, workbook, payload)
		}
		return h.workbookJob(ctx, workbook, payload)
	}
}

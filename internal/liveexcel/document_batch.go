package liveexcel

import (
	"context"
	"encoding/json"
	"fmt"
	"net/http"

	"officeroutines/internal/documentbatch"
)

type batchRunRequest struct {
	RunID string `json:"run_id"`
}

func (s *service) batchStore() documentbatch.Store {
	return documentbatch.Store{Directory: s.workbooks.library.BatchRunsDirectory(), Instance: s.workbooks.instance}
}

func (s *service) documentBatch(w http.ResponseWriter, r *http.Request) {
	var request documentbatch.Request
	if err := decodeRequest(w, r, &request, documentbatch.MaxBytes+1); err != nil {
		replyError(w, err)
		return
	}
	if err := request.Validate(); err != nil {
		replyError(w, err)
		return
	}
	if request.Backend != "live" {
		replyError(w, fmt.Errorf("the Office pane accepts live batches"))
		return
	}
	if request.RunID == "" {
		request.RunID = documentbatch.NewRunID()
	}
	receipt, err := s.batchStore().Run(request.RunID, request.File, request, func() documentbatch.Receipt {
		return documentbatch.Receipt{Backend: "live", Outcome: s.liveOutcome(r.Context(), request)}
	})
	if err != nil {
		replyError(w, err)
		return
	}
	_ = json.NewEncoder(w).Encode(frame{Type: "done", BatchReceipt: &receipt})
}

func (s *service) liveOutcome(ctx context.Context, request documentbatch.Request) documentbatch.Outcome {
	return func() documentbatch.Outcome {
		reply, err := s.workbooks.run(ctx, request.File, command{Type: "document-batch", DocumentBatch: &request}, nil)
		if err != nil {
			status := documentbatch.Failed
			if WriteUnconfirmed(err) {
				status = documentbatch.Unconfirmed
			}
			return documentbatch.Outcome{Status: status, Message: err.Error()}
		}
		outcome := reply.DocumentOutcome
		if outcome != nil {
			switch outcome.Status {
			case documentbatch.Failed, documentbatch.RolledBack, documentbatch.Unconfirmed:
				outcome.Results = nil
				return *outcome
			case documentbatch.Verified:
				if len(outcome.Results) == len(request.Commands) {
					return *outcome
				}
			}
		}
		status := documentbatch.Failed
		if request.Writes() {
			status = documentbatch.Unconfirmed
		}
		return documentbatch.Outcome{Status: status, Message: "the Office pane returned an invalid batch outcome"}
	}()
}

func (s *service) documentBatchRun(w http.ResponseWriter, r *http.Request) {
	var request batchRunRequest
	if err := decodeRequest(w, r, &request, 4096); err != nil {
		replyError(w, err)
		return
	}
	receipt, err := s.batchStore().Read(request.RunID)
	if err != nil {
		replyError(w, err)
		return
	}
	if receipt.Backend != "live" {
		replyError(w, fmt.Errorf("read this batch with its saved backend"))
		return
	}
	_ = json.NewEncoder(w).Encode(frame{Type: "done", BatchReceipt: &receipt})
}

func (c *Client) DocumentBatch(ctx context.Context, request documentbatch.Request) (documentbatch.Receipt, error) {
	reply, err := c.call(ctx, "document-batch", request, nil)
	if err != nil {
		return documentbatch.Receipt{}, err
	}
	return *reply.BatchReceipt, nil
}

func (c *Client) DocumentBatchRun(ctx context.Context, id string) (documentbatch.Receipt, error) {
	reply, err := c.call(ctx, "document-batch-run", batchRunRequest{RunID: id}, nil)
	if err != nil {
		return documentbatch.Receipt{}, err
	}
	return *reply.BatchReceipt, nil
}

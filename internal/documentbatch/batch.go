// Package documentbatch records how each document change ended, under a run
// ID, so a caller that lost the reply can read the outcome instead of
// repeating the change.
package documentbatch

import (
	"encoding/json"
	"regexp"
)

// The outcomes a change can have.
const (
	Verified    = "verified"
	RolledBack  = "rolled_back"
	Unconfirmed = "unconfirmed"
	Failed      = "failed"
)

type Outcome struct {
	Status     string            `json:"status"`
	FailedStep int               `json:"failed_step,omitempty"`
	Message    string            `json:"message,omitempty"`
	Results    []json.RawMessage `json:"results,omitempty"`
}

var runName = regexp.MustCompile(`^[A-Za-z0-9][A-Za-z0-9_-]{0,63}$`)

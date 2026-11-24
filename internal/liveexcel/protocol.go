package liveexcel

import "officerelay/internal/data"

const (
	protocolVersion = 1
	maxFrameBytes   = 1 << 20
)

type hello struct {
	Version  int    `json:"protocol"`
	Workbook string `json:"workbook"`
	PairCode string `json:"pair_code"`
}

type command struct {
	Type   string          `json:"type"`
	ID     string          `json:"id"`
	Tables []string        `json:"tables,omitempty"`
	Patch  *data.LivePatch `json:"patch,omitempty"`
}

type frame struct {
	Type      string          `json:"type"`
	ID        string          `json:"id,omitempty"`
	Binding   string          `json:"binding,omitempty"`
	Revision  uint64          `json:"revision"`
	Batch     *data.LiveBatch `json:"batch,omitempty"`
	Syncs     int             `json:"office_syncs,omitempty"`
	Rows      int             `json:"rows,omitempty"`
	Cells     int             `json:"cells,omitempty"`
	Message   string          `json:"message,omitempty"`
	Uncertain bool            `json:"uncertain,omitempty"`
}

package data

import "context"

type LiveVersion struct {
	Binding  string `json:"binding"`
	Revision uint64 `json:"revision"`
}

// LiveBatch contains either the table's headers and row count, or a batch of
// data rows. Both name the requested table. Geometry excludes totals rows.
type LiveBatch struct {
	Table    string     `json:"table"`
	TableID  string     `json:"table_id,omitempty"`
	Headers  []string   `json:"headers,omitempty"`
	RowCount int        `json:"row_count,omitempty"`
	Rows     [][]string `json:"rows,omitempty"`
}

type LiveCapture struct {
	Version LiveVersion `json:"version"`
	Syncs   int         `json:"office_syncs"`
}

const (
	MaxLivePatchCells = 2000
	MaxLivePatchBytes = 512 << 10
)

type LivePatch struct {
	Workbook         string      `json:"workbook"`
	Table            string      `json:"table"`
	Version          LiveVersion `json:"version"`
	Headers          []string    `json:"headers"`
	Keys             []string    `json:"keys"`
	Rows             [][]any     `json:"rows"`
	Mask             [][]bool    `json:"mask,omitempty"`
	Preview          bool        `json:"preview,omitempty"`
	RecipeDateSystem *int        `json:"recipe_date_system,omitempty"`
}

type LiveWrite struct {
	Workbook string      `json:"workbook"`
	Table    string      `json:"table"`
	Version  LiveVersion `json:"version"`
	Rows     int         `json:"rows"`
	Cells    int         `json:"cells"`
	Syncs    int         `json:"office_syncs"`
}

// LiveExcel operates on the workbook selected in a connected Excel pane.
type LiveExcel interface {
	Version(ctx context.Context, workbook string) (LiveVersion, error)
	Capture(ctx context.Context, workbook string, tables []string, receive func(LiveBatch) error) (LiveCapture, error)
	Patch(ctx context.Context, patch LivePatch) (LiveWrite, error)
}

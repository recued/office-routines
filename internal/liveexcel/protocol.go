package liveexcel

import (
	"encoding/json"

	"officeroutines/internal/data"
	"officeroutines/internal/documentbatch"
	"officeroutines/internal/ooxml"
)

const (
	protocolVersion = 1
	maxFrameBytes   = 1 << 20
)

type hello struct {
	Version            int       `json:"protocol"`
	Workbook           string    `json:"workbook,omitempty"`
	PairCode           string    `json:"pair_code,omitempty"`
	Document           string    `json:"document,omitempty"`
	Enrollment         string    `json:"enrollment,omitempty"`
	App                ooxml.App `json:"app,omitempty"`
	OfficeCommands     bool      `json:"office_commands,omitempty"`
	CellValues         bool      `json:"cell_values,omitempty"`
	RecipeSelection    bool      `json:"recipe_selection,omitempty"`
	RecipeRowSelection bool      `json:"recipe_row_selection,omitempty"`
	RecipeSum          bool      `json:"recipe_sum,omitempty"`
	RecipeSumEdits     bool      `json:"recipe_sum_edits,omitempty"`
	RecipeSums         bool      `json:"recipe_sums,omitempty"`
	RecipeNamedSums    bool      `json:"recipe_named_sums,omitempty"`
	RecipeRowSums      bool      `json:"recipe_row_sums,omitempty"`
	RecipePreview      bool      `json:"recipe_preview,omitempty"`
	SlideCopies        bool      `json:"slide_copies,omitempty"`
}

type command struct {
	Type   string          `json:"type"`
	ID     string          `json:"id"`
	Tables []string        `json:"tables,omitempty"`
	Patch  *data.LivePatch `json:"patch,omitempty"`
	Text   *textRequest    `json:"text,omitempty"`
	Office *officeFrame    `json:"office,omitempty"`
}

type frame struct {
	Type          string                        `json:"type"`
	ID            string                        `json:"id,omitempty"`
	Binding       string                        `json:"binding,omitempty"`
	Workbook      string                        `json:"workbook,omitempty"`
	Alias         string                        `json:"alias,omitempty"`
	Enrollment    string                        `json:"enrollment,omitempty"`
	Revision      uint64                        `json:"revision"`
	Batch         *data.LiveBatch               `json:"batch,omitempty"`
	Syncs         int                           `json:"office_syncs,omitempty"`
	Rows          int                           `json:"rows,omitempty"`
	Cells         int                           `json:"cells,omitempty"`
	Selection     string                        `json:"selection,omitempty"`
	Sum           *data.ExcelSumResult          `json:"sum,omitempty"`
	Sums          []data.ExcelSumResult         `json:"sums,omitempty"`
	EditPreview   *data.ExcelEditPreview        `json:"edit_preview,omitempty"`
	PreviewID     string                        `json:"preview_id,omitempty"`
	Message       string                        `json:"message,omitempty"`
	Code          string                        `json:"code,omitempty"`
	FailedStep    int                           `json:"failed_step,omitempty"`
	Uncertain     bool                          `json:"uncertain,omitempty"`
	Recipe        *recipeRequest                `json:"recipe,omitempty"`
	Recipes       *recipeReply                  `json:"recipes,omitempty"`
	PairingCode   string                        `json:"pairing_code,omitempty"`
	Picker        bool                          `json:"picker,omitempty"`
	DesktopApp    bool                          `json:"desktop_app,omitempty"`
	WorkbookJobs  bool                          `json:"workbook_jobs,omitempty"`
	Job           json.RawMessage               `json:"job,omitempty"`
	Text          []ooxml.TextChange            `json:"text,omitempty"`
	Office        *officeReply                  `json:"office,omitempty"`
	BatchReceipt  *documentbatch.Receipt        `json:"batch_receipt,omitempty"`
	LiveDocuments *[]LiveDocument               `json:"live_documents,omitempty"`
	TaskPanes     *map[ooxml.App]ooxml.TaskPane `json:"task_panes,omitempty"`
	// An export frame is one slice of a document file: its place, the number
	// of slices, and the bytes. The export's done frame sums them.
	SliceIndex int            `json:"slice_index,omitempty"`
	SliceCount int            `json:"slice_count,omitempty"`
	Data       []byte         `json:"data,omitempty"`
	Export     *exportSummary `json:"export,omitempty"`
}

package data

import (
	"context"
	"fmt"
	"regexp"
	"strings"
)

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
	// Reserve room in the live reply for the rest of the recipe preview.
	MaxExcelEditPreviewBytes = 256 << 10
)

var previewID = regexp.MustCompile(`^[0-9a-f]{64}$`)

func ValidPreviewID(id string) bool { return previewID.MatchString(id) }

// ExcelSelection addresses a worksheet range, a table column, or a keyed table row.
type ExcelSelection struct {
	Worksheet string             `json:"worksheet,omitempty" jsonschema:"Worksheet name for an A1 range"`
	Range     string             `json:"range,omitempty" jsonschema:"Contiguous A1 range, including an entire worksheet column or row such as B:B or 7:7"`
	Table     string             `json:"table,omitempty" jsonschema:"Named Excel table for a column or keyed row"`
	Column    string             `json:"column,omitempty" jsonschema:"Table column header, selecting just the data cells"`
	Row       *ExcelRowSelection `json:"row,omitempty" jsonschema:"One table row identified by a typed key"`
}

const (
	selectionColumn = `\$?[A-Za-z]{1,3}`
	selectionRow    = `\$?[1-9][0-9]{0,6}`
	selectionCell   = selectionColumn + selectionRow
)

var selectionRange = regexp.MustCompile("^(" + selectionCell + "(:" + selectionCell + ")?|" +
	selectionColumn + ":" + selectionColumn + "|" + selectionRow + ":" + selectionRow + ")$")

func (selection ExcelSelection) Validate() error {
	if selection.Row != nil {
		_, err := selection.RowSource()
		return err
	}
	if selection.Table != "" || selection.Column != "" {
		if strings.TrimSpace(selection.Table) == "" || strings.TrimSpace(selection.Column) == "" ||
			selection.Worksheet != "" || selection.Range != "" {
			return fmt.Errorf("a table selection needs only a table and column name")
		}
		return nil
	}
	if strings.TrimSpace(selection.Worksheet) == "" || !selectionRange.MatchString(selection.Range) {
		return fmt.Errorf("a worksheet selection needs a sheet name and one contiguous A1 range")
	}
	return nil
}

// RowSource converts the selection's typed key to the same form used by recorded SUMs.
func (selection ExcelSelection) RowSource() (*ExcelRowSource, error) {
	if selection.Row == nil || selection.Worksheet != "" || selection.Range != "" || selection.Column != "" {
		return nil, fmt.Errorf("a keyed selection needs only a table and row")
	}
	row := selection.Row
	key, err := row.ExcelRowKey.scalar()
	if err != nil {
		return nil, err
	}
	source := &ExcelRowSource{
		Table: selection.Table, KeyColumn: row.KeyColumn, Key: key, Columns: row.Columns, DateSystem: row.DateSystem,
	}
	if err := source.validate(); err != nil {
		return nil, err
	}
	return source, nil
}

type LivePatch struct {
	Workbook         string          `json:"workbook"`
	Table            string          `json:"table"`
	Version          LiveVersion     `json:"version"`
	Headers          []string        `json:"headers"`
	Keys             []string        `json:"keys"`
	Rows             [][]any         `json:"rows"`
	Mask             [][]bool        `json:"mask,omitempty"`
	Preview          bool            `json:"preview,omitempty"`
	PreviewID        string          `json:"preview_id,omitempty"`
	PreviewRecipe    string          `json:"preview_recipe,omitempty"`
	RecipeDateSystem *int            `json:"recipe_date_system,omitempty"`
	Selection        *ExcelSelection `json:"selection,omitempty"`
	Sum              *ExcelSum       `json:"sum,omitempty"`
	Sums             []ExcelSum      `json:"sums,omitempty"`
}

func (patch LivePatch) SumSpecs() []ExcelSum {
	if patch.Sum != nil {
		return []ExcelSum{*patch.Sum}
	}
	return patch.Sums
}

func (patch LivePatch) HasNamedSumDestination() bool {
	for _, sum := range patch.SumSpecs() {
		if sum.Destination.Name != "" {
			return true
		}
	}
	return false
}

func (patch LivePatch) HasRowSumSource() bool {
	for _, sum := range patch.SumSpecs() {
		if sum.RowSource != nil {
			return true
		}
	}
	return false
}

func (patch LivePatch) ValidateSums() error {
	if patch.Sum != nil && len(patch.Sums) != 0 {
		return fmt.Errorf("use either sum or sums in the recipe")
	}
	if len(patch.SumSpecs()) != 0 && patch.Selection != nil {
		return fmt.Errorf("remove the final Excel selection to include SUM formulas")
	}
	return ValidateExcelSums(patch.SumSpecs())
}

type LiveWrite struct {
	Workbook    string            `json:"workbook"`
	Table       string            `json:"table"`
	Version     LiveVersion       `json:"version"`
	Rows        int               `json:"rows"`
	Cells       int               `json:"cells"`
	Syncs       int               `json:"office_syncs"`
	Selection   string            `json:"selection,omitempty"`
	Sum         *ExcelSumResult   `json:"sum,omitempty"`
	Sums        []ExcelSumResult  `json:"sums,omitempty"`
	EditPreview *ExcelEditPreview `json:"edit_preview,omitempty"`
	PreviewID   string            `json:"preview_id,omitempty"`
}

// ExcelEditPreview describes the planned value writes in one table. Omitted counts
// additional edits whose details exceeded the preview budget.
type ExcelEditPreview struct {
	Table     string          `json:"table"`
	Worksheet string          `json:"worksheet"`
	Edits     []ExcelCellEdit `json:"edits"`
	Omitted   int             `json:"omitted,omitempty"`
}

type ExcelCellEdit struct {
	Cell   string         `json:"cell"`
	Column string         `json:"column"`
	Key    map[string]any `json:"key"`
	Before any            `json:"before" jsonschema:"Current Excel value as text, a number, a boolean, or null for a blank cell"`
	After  any            `json:"after" jsonschema:"Planned Excel value as text, a number, a boolean, or null to clear the cell"`
}

// LiveExcel operates on the workbook selected in a connected Excel pane.
type LiveExcel interface {
	Version(ctx context.Context, workbook string) (LiveVersion, error)
	Capture(ctx context.Context, workbook string, tables []string, receive func(LiveBatch) error) (LiveCapture, error)
	Patch(ctx context.Context, patch LivePatch) (LiveWrite, error)
}

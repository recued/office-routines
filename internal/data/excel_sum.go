package data

import (
	"fmt"
	"math"
	"regexp"
	"strconv"
	"strings"
	"unicode"
	"unicode/utf16"

	"github.com/xuri/excelize/v2"
)

// ExcelSum writes a SUM formula over a range or the selected columns of a keyed row.
type ExcelSum struct {
	Source      ExcelSelection  `json:"source,omitzero"`
	RowSource   *ExcelRowSource `json:"row_source,omitempty"`
	Destination ExcelCellRef    `json:"destination"`
}

type ExcelRowSource struct {
	Table      string   `json:"table"`
	KeyColumn  string   `json:"key_column"`
	Key        any      `json:"key"`
	Columns    []string `json:"columns"`
	DateSystem int      `json:"date_system,omitempty"`
}

// ExcelRowKey keeps text IDs, numbers, and booleans distinct at API boundaries.
type ExcelRowKey struct {
	KeyColumn  string   `json:"key_column" jsonschema:"Header of the unique key column"`
	Value      *string  `json:"value,omitempty" jsonschema:"Text key, including numeric-looking text such as 019"`
	Number     *float64 `json:"number,omitempty" jsonschema:"Numeric Excel key"`
	Boolean    *bool    `json:"boolean,omitempty" jsonschema:"Boolean Excel key"`
	DateSystem int      `json:"date_system,omitempty" jsonschema:"Excel date system, 1900 or 1904, for a numeric date key"`
}

type ExcelRowSelection struct {
	ExcelRowKey
	Columns []string `json:"columns,omitempty" jsonschema:"Headers to use on this row. Optional when selecting the whole table row"`
}

func (key ExcelRowKey) scalar() (any, error) {
	var keys []any
	if key.Value != nil {
		keys = append(keys, *key.Value)
	}
	if key.Number != nil {
		keys = append(keys, *key.Number)
	}
	if key.Boolean != nil {
		keys = append(keys, *key.Boolean)
	}
	if len(keys) != 1 {
		return nil, fmt.Errorf("a keyed row needs exactly one of value, number, or boolean")
	}
	return keys[0], nil
}

type ExcelCellRef struct {
	Worksheet string `json:"worksheet,omitempty"`
	Cell      string `json:"cell,omitempty"`
	Name      string `json:"name,omitempty"`
}

type ExcelSumResult struct {
	Source          ExcelSelection `json:"source"`
	SourceCells     []string       `json:"source_cells,omitempty"`
	Destination     ExcelCellRef   `json:"destination"`
	DestinationName string         `json:"destination_name,omitempty"`
	Formula         string         `json:"formula"`
	Value           *float64       `json:"value,omitempty"`
}

var excelCellRef = regexp.MustCompile("^" + selectionCell + "$")

func ValidExcelScalar(value any) bool {
	switch v := value.(type) {
	case string:
		length := 0
		for _, r := range v {
			length += utf16.RuneLen(r)
		}
		return length <= 32767
	case float64:
		return !math.IsNaN(v) && !math.IsInf(v, 0)
	case bool, nil:
		return true
	default:
		return false
	}
}

func (source ExcelRowSource) validate() error {
	if strings.TrimSpace(source.Table) == "" || strings.TrimSpace(source.KeyColumn) == "" ||
		!ValidExcelScalar(source.Key) || source.Key == nil || source.Key == "" {
		return fmt.Errorf("a keyed row needs a named table, key header, and nonblank scalar key")
	}
	if source.DateSystem != 0 && source.DateSystem != 1900 && source.DateSystem != 1904 {
		return fmt.Errorf("row date_system must be 1900 or 1904")
	}
	if len(source.Columns) > 255 {
		return fmt.Errorf("a keyed row can use up to 255 column headers")
	}
	seen := make(map[string]bool)
	for _, column := range source.Columns {
		if strings.TrimSpace(column) == "" || seen[column] {
			return fmt.Errorf("a keyed row needs distinct, nonblank column headers")
		}
		seen[column] = true
	}
	return nil
}

func (ref ExcelCellRef) Validate() error {
	if ref.Name != "" {
		if ref.Worksheet != "" || ref.Cell != "" {
			return fmt.Errorf("use one workbook name or a sheet and cell for each SUM destination")
		}
		if strings.ContainsAny(ref.Name, "![]") || strings.IndexFunc(ref.Name, func(r rune) bool {
			return unicode.IsSpace(r) || unicode.IsControl(r)
		}) >= 0 {
			return fmt.Errorf("a named SUM destination needs a workbook-scoped Excel name")
		}
		return nil
	}
	if strings.TrimSpace(ref.Worksheet) == "" || !excelCellRef.MatchString(ref.Cell) {
		return fmt.Errorf("a SUM destination needs a workbook name or a sheet name and one A1 cell")
	}
	col, row, err := excelize.CellNameToCoordinates(ref.Cell)
	if err != nil || col < 1 || col > excelize.MaxColumns || row < 1 || row > excelize.TotalRows {
		return fmt.Errorf("the SUM destination is outside Excel's worksheet bounds")
	}
	return nil
}

func (sum ExcelSum) Validate() error {
	if sum.RowSource != nil {
		if sum.Source != (ExcelSelection{}) {
			return fmt.Errorf("use either source or row_source for a SUM")
		}
		if err := sum.RowSource.validate(); err != nil {
			return err
		}
		if len(sum.RowSource.Columns) == 0 {
			return fmt.Errorf("a keyed SUM source needs at least one column header")
		}
		return sum.Destination.Validate()
	}
	if sum.Source.Row != nil {
		return fmt.Errorf("use row_source for a keyed SUM recipe")
	}
	if err := sum.Source.Validate(); err != nil {
		return err
	}
	if err := sum.Destination.Validate(); err != nil {
		return err
	}
	if sum.Source.Table == "" {
		bounds, err := excelRangeBounds(sum.Source.Range)
		if err != nil {
			return err
		}
		if sum.Destination.Name == "" {
			col, row, _ := excelize.CellNameToCoordinates(sum.Destination.Cell)
			if bounds.contains(col, row) && strings.EqualFold(sum.Source.Worksheet, sum.Destination.Worksheet) {
				return fmt.Errorf("the SUM destination is inside its source range")
			}
		}
	}
	return nil
}

// ValidateExcelSums validates separate outputs and checks for overlap where a
// source and destination are known. Revalidate after resolving workbook names
// and table columns.
func ValidateExcelSums(sums []ExcelSum) error {
	if len(sums) > MaxLivePatchCells {
		return fmt.Errorf("a recipe can write up to %d SUM results", MaxLivePatchCells)
	}
	layouts := make([]excelSumLayout, len(sums))
	for i, sum := range sums {
		if err := sum.Validate(); err != nil {
			return err
		}
		layout := &layouts[i]
		layout.destination, layout.worksheet = sum.Destination, sum.Source.Worksheet
		if sum.Source.Range != "" {
			bounds, _ := excelRangeBounds(sum.Source.Range)
			layout.sources = []excelBounds{bounds}
		}
	}
	return validateSumLayout(layouts)
}

// ValidateResolvedExcelSums checks physical source cells and destinations before any writes.
func ValidateResolvedExcelSums(sums []ExcelSumResult) error {
	layouts := make([]excelSumLayout, len(sums))
	for i, sum := range sums {
		layout := &layouts[i]
		layout.destination, layout.worksheet = sum.Destination, sum.Source.Worksheet
		refs := sum.SourceCells
		if len(refs) == 0 {
			refs = []string{sum.Source.Range}
		}
		for _, ref := range refs {
			bounds, err := excelRangeBounds(ref)
			if err != nil {
				return err
			}
			layout.sources = append(layout.sources, bounds)
		}
	}
	return validateSumLayout(layouts)
}

type excelSumLayout struct {
	destination ExcelCellRef
	worksheet   string
	sources     []excelBounds
}

func validateSumLayout(layouts []excelSumLayout) error {
	outputs := make(map[ExcelCellRef]bool, len(layouts))
	for i, layout := range layouts {
		dest := layout.destination
		identity := ExcelCellRef{
			Name: strings.ToUpper(dest.Name), Worksheet: strings.ToUpper(dest.Worksheet),
			Cell: strings.ToUpper(strings.ReplaceAll(dest.Cell, "$", "")),
		}
		if outputs[identity] {
			if dest.Name != "" {
				return fmt.Errorf("the recipe writes more than one SUM to workbook name %q", dest.Name)
			}
			return fmt.Errorf("the recipe writes more than one SUM to %s!%s", dest.Worksheet, dest.Cell)
		}
		outputs[identity] = true
		if dest.Name != "" {
			continue
		}
		column, row, _ := excelize.CellNameToCoordinates(dest.Cell)
		for j, other := range layouts {
			if !strings.EqualFold(dest.Worksheet, other.worksheet) {
				continue
			}
			for _, bounds := range other.sources {
				if bounds.contains(column, row) {
					if i == j {
						return fmt.Errorf("the SUM destination is inside its source range")
					}
					return fmt.Errorf("SUM destination %s!%s is inside another SUM's source range", dest.Worksheet, dest.Cell)
				}
			}
		}
	}
	return nil
}

type excelBounds struct {
	firstColumn, lastColumn, firstRow, lastRow int
}

func (bounds excelBounds) contains(column, row int) bool {
	return column >= bounds.firstColumn && column <= bounds.lastColumn && row >= bounds.firstRow && row <= bounds.lastRow
}

// excelRangeBounds takes a validated worksheet-local A1 reference. A row or
// column span covers the corresponding full worksheet dimension.
func excelRangeBounds(reference string) (excelBounds, error) {
	start, end, pair := strings.Cut(strings.ReplaceAll(reference, "$", ""), ":")
	if !pair {
		end = start
	}
	firstColumn, lastColumn := 1, excelize.MaxColumns
	firstRow, lastRow := 1, excelize.TotalRows
	var firstErr, lastErr error
	switch {
	case excelCellRef.MatchString(start) && excelCellRef.MatchString(end):
		firstColumn, firstRow, firstErr = excelize.CellNameToCoordinates(start)
		lastColumn, lastRow, lastErr = excelize.CellNameToCoordinates(end)
	case pair && len(start) != 0 && start[0] >= '0' && start[0] <= '9':
		firstRow, firstErr = strconv.Atoi(start)
		lastRow, lastErr = strconv.Atoi(end)
	default:
		firstColumn, firstErr = excelize.ColumnNameToNumber(start)
		lastColumn, lastErr = excelize.ColumnNameToNumber(end)
	}
	if firstErr != nil || lastErr != nil || firstColumn < 1 || lastColumn > excelize.MaxColumns ||
		firstColumn > lastColumn || firstRow < 1 || lastRow > excelize.TotalRows || firstRow > lastRow {
		return excelBounds{}, fmt.Errorf("invalid Excel source range %q", reference)
	}
	return excelBounds{firstColumn, lastColumn, firstRow, lastRow}, nil
}

package jobs

import (
	"context"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"path/filepath"
	"slices"
	"strings"

	"github.com/xuri/excelize/v2"
	"officeroutines/internal/data"
	"officeroutines/internal/ooxml"
)

const amountJobKind = "compare_amounts"
const maxAmountCells = 10000
const amountPreviewGroups = 25

type AmountSource struct {
	Path     string `json:"path,omitempty"`
	Sheet    string `json:"sheet"`
	Column   string `json:"column"`
	FirstRow int    `json:"first_row"`
	LastRow  int    `json:"last_row,omitempty"`
}

type AmountJob struct {
	Version int          `json:"version"`
	Kind    string       `json:"kind"`
	Scale   *int         `json:"scale,omitempty"`
	Left    AmountSource `json:"left"`
	Right   AmountSource `json:"right"`
	Output  string       `json:"output,omitempty"`
}

type AmountCell struct {
	Row   int    `json:"row"`
	Value string `json:"value"`
}

type AmountGroup struct {
	Amount string `json:"amount"`
	Left   int    `json:"left"`
	Right  int    `json:"right"`
}

type AmountReview struct {
	Digest      string        `json:"digest"`
	Differences int           `json:"differences"`
	Groups      []AmountGroup `json:"groups"`
	LeftRows    []int         `json:"left_rows"`
	RightRows   []int         `json:"right_rows"`
	details     []amountDifference
}

type amountDifference struct {
	AmountGroup
	rows *[2][]int
}

func InspectAmountWorkbook(path string) (sheets []string, err error) {
	err = withReportWorkbook(context.Background(), path, func(book *ooxml.Workbook) error {
		sheets = book.SheetNames()
		return nil
	})
	return sheets, err
}

func PreviewAmountJob(ctx context.Context, path, directory string) (AmountReview, error) {
	payload, err := readJob(ctx, path)
	if err != nil {
		return AmountReview{}, err
	}
	var spec AmountJob
	if err := decodeSpec(payload, &spec); err != nil {
		return AmountReview{}, err
	}
	if directory == "" {
		directory = filepath.Dir(path)
	}
	return compareAmounts(ctx, spec, directory, nil)
}

// An empty source path denotes an explicitly supplied snapshot of the
// current Excel pane. Saved jobs use paths for both sources.
func amountSources(spec AmountJob, directory string) ([2]AmountSource, int, error) {
	sources := [2]AmountSource{spec.Left, spec.Right}
	scale := 2
	if spec.Scale != nil {
		scale = *spec.Scale
	}
	if spec.Version != 1 || spec.Kind != amountJobKind || scale < 0 || scale > 18 {
		return sources, 0, fmt.Errorf("choose an OfficeRoutines amount comparison with decimal places from 0 to 18")
	}
	for i := range sources {
		source := &sources[i]
		if source.Path != "" {
			path, err := filepath.Abs(relativeTo(directory, source.Path))
			if err != nil {
				return sources, 0, err
			}
			if err := requireExtension(path, ".xlsx"); err != nil {
				return sources, 0, err
			}
			source.Path = path
		}
		source.Column = strings.ToUpper(strings.TrimSpace(source.Column))
		column, err := excelize.ColumnNameToNumber(source.Column)
		if err != nil || column > excelize.MaxColumns || source.Sheet == "" ||
			source.FirstRow < 1 || source.FirstRow > excelize.TotalRows ||
			source.LastRow < 0 || source.LastRow > excelize.TotalRows ||
			source.LastRow != 0 && source.LastRow < source.FirstRow {
			return sources, 0, fmt.Errorf("input %d needs a worksheet, one column letter, and valid data rows", i+1)
		}
	}
	return sources, scale, nil
}

type amountOccurrence struct {
	Row    int
	Amount int64
}

func compareAmounts(ctx context.Context, spec AmountJob, directory string, live *[2][]AmountCell) (AmountReview, error) {
	result := AmountReview{Groups: []AmountGroup{}, LeftRows: []int{}, RightRows: []int{}}
	sources, scale, err := amountSources(spec, directory)
	if err != nil {
		return result, err
	}
	var inputs [2][]amountOccurrence
	byAmount := make(map[int64]*[2][]int)
	for i, source := range sources {
		var cells []AmountCell
		if source.Path == "" {
			if live == nil {
				return result, fmt.Errorf("input %d needs a saved XLSX workbook", i+1)
			}
			cells = live[i]
		} else if cells, err = readAmountCells(ctx, source); err != nil {
			return result, err
		}
		if len(cells) > maxAmountCells {
			return result, fmt.Errorf("input %d exceeds %d amount cells", i+1, maxAmountCells)
		}
		previous := source.FirstRow - 1
		for _, cell := range cells {
			if cell.Row <= previous || cell.Row > excelize.TotalRows || source.LastRow != 0 && cell.Row > source.LastRow {
				return result, fmt.Errorf("input %d returned invalid worksheet coordinates", i+1)
			}
			previous = cell.Row
			value := strings.TrimSpace(cell.Value)
			if value == "" {
				continue
			}
			number, err := data.ScaledInteger(value, scale)
			if err != nil {
				return result, fmt.Errorf("%s!%s%d on side %d needs an exact amount with up to %d decimal places",
					source.Sheet, source.Column, cell.Row, i+1, scale)
			}
			inputs[i] = append(inputs[i], amountOccurrence{Row: cell.Row, Amount: number})
			group := byAmount[number]
			if group == nil {
				group = new([2][]int)
				byAmount[number] = group
			}
			group[i] = append(group[i], cell.Row)
		}
	}
	if len(inputs[0])+len(inputs[1]) == 0 {
		return result, fmt.Errorf("the selected columns contain no amounts")
	}
	differences := make([]int64, 0)
	for amount, group := range byAmount {
		if len(group[0]) != len(group[1]) {
			differences = append(differences, amount)
		}
	}
	slices.Sort(differences)
	result.Differences = len(differences)
	for _, amount := range differences {
		group := byAmount[amount]
		counts := AmountGroup{Amount: data.DecimalText(amount, scale), Left: len(group[0]), Right: len(group[1])}
		if len(result.Groups) < amountPreviewGroups {
			result.Groups = append(result.Groups, counts)
		}
		result.details = append(result.details, amountDifference{AmountGroup: counts, rows: group})
		result.LeftRows = append(result.LeftRows, group[0]...)
		result.RightRows = append(result.RightRows, group[1]...)
	}
	slices.Sort(result.LeftRows)
	slices.Sort(result.RightRows)
	// The digest describes the chosen coordinates and exact amounts so the
	// same preview can be verified in a saved copy of an open workbook.
	for i := range sources {
		sources[i].Path = ""
	}
	digest := sha256.New()
	if err := json.NewEncoder(digest).Encode(struct {
		Sources [2]AmountSource
		Scale   int
		Inputs  [2][]amountOccurrence
	}{sources, scale, inputs}); err != nil {
		return result, err
	}
	result.Digest = hex.EncodeToString(digest.Sum(nil))
	return result, nil
}

func readAmountCells(ctx context.Context, source AmountSource) ([]AmountCell, error) {
	var cells []AmountCell
	column, _ := excelize.ColumnNameToNumber(source.Column)
	err := withReportWorkbook(ctx, source.Path, func(book *ooxml.Workbook) error {
		err := book.Cells(ctx, source.Sheet, nil, func(row int, values []ooxml.ExcelCell) error {
			if source.LastRow != 0 && row > source.LastRow {
				return io.EOF
			}
			if row < source.FirstRow || len(values) < column {
				return nil
			}
			cell := values[column-1]
			if cell.Type == "e" || cell.Formula != nil && cell.Value == "" && cell.Type != "str" {
				return fmt.Errorf("%s!%s%d has an error or needs a saved formula result", source.Sheet, source.Column, row)
			}
			if strings.TrimSpace(cell.Value) != "" {
				if len(cells) == maxAmountCells {
					return fmt.Errorf("%s!%s exceeds %d amount cells", source.Sheet, source.Column, maxAmountCells)
				}
				cells = append(cells, AmountCell{Row: row, Value: cell.Value})
			}
			return nil
		})
		if errors.Is(err, io.EOF) {
			return nil
		}
		return err
	})
	return cells, err
}

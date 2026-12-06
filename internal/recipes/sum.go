package recipes

import (
	"context"
	"fmt"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"

	"officeroutines/internal/data"
	"officeroutines/internal/officecli"
	"officeroutines/internal/ooxml"
	"officeroutines/internal/staging"
)

type savedSum struct {
	result data.ExcelSumResult
	cell   ooxml.ExcelCell
}

func prepareSums(ctx context.Context, book *ooxml.Workbook, area *staging.Area, specs []data.ExcelSum) ([]savedSum, error) {
	resolved := make([]data.ExcelSumResult, len(specs))
	bySheet := make(map[string][]string)
	for i, spec := range specs {
		sum, err := resolveSavedSum(ctx, book, area, spec)
		if err != nil {
			return nil, fmt.Errorf("SUM %d: %w", i+1, err)
		}
		resolved[i] = sum
		dest := sum.Destination
		bySheet[dest.Worksheet] = append(bySheet[dest.Worksheet], dest.Cell)
	}
	if err := data.ValidateResolvedExcelSums(resolved); err != nil {
		return nil, err
	}
	cells := make(map[string]map[string]ooxml.ExcelCell, len(bySheet))
	plans := make([]savedSum, 0, len(resolved))
	for _, sum := range resolved {
		dest := sum.Destination
		if cells[dest.Worksheet] == nil {
			targets, err := book.ScalarFormulaTargets(ctx, dest.Worksheet, bySheet[dest.Worksheet], area)
			if err != nil {
				return nil, err
			}
			cells[dest.Worksheet] = targets
		}
		plans = append(plans, savedSum{result: sum, cell: cells[dest.Worksheet][dest.Cell]})
	}
	return plans, nil
}

func resolveSavedSum(ctx context.Context, book *ooxml.Workbook, area *staging.Area, sum data.ExcelSum) (data.ExcelSumResult, error) {
	result := data.ExcelSumResult{Source: sum.Source, Destination: sum.Destination, DestinationName: sum.Destination.Name}
	var err error
	switch {
	case sum.RowSource != nil:
		result.Source.Worksheet, result.SourceCells, err = sumRowCells(ctx, book, area, *sum.RowSource)
	case sum.Source.Table != "":
		result.Source, err = sumTableRange(book, sum.Source.Table, sum.Source.Column)
	default:
		result.Source.Worksheet, err = book.Sheet(sum.Source.Worksheet)
		result.Source.Range = strings.ToUpper(strings.ReplaceAll(sum.Source.Range, "$", ""))
	}
	if err != nil {
		return result, err
	}
	dest := &result.Destination
	if dest.Name != "" {
		dest.Worksheet, dest.Cell, err = book.NamedCell(dest.Name)
		dest.Name = ""
	} else {
		dest.Worksheet, err = book.Sheet(dest.Worksheet)
		dest.Cell = strings.ToUpper(strings.ReplaceAll(dest.Cell, "$", ""))
	}
	if err != nil {
		return result, err
	}
	refs := result.SourceCells
	if len(refs) == 0 {
		refs = []string{result.Source.Range}
	}
	prefix := ""
	if result.Source.Worksheet != dest.Worksheet {
		prefix = "'" + strings.ReplaceAll(result.Source.Worksheet, "'", "''") + "'!"
	}
	result.Formula = "=SUM(" + prefix + strings.Join(refs, ","+prefix) + ")"
	return result, nil
}

func sumRowCells(ctx context.Context, book *ooxml.Workbook, area *staging.Area, source data.ExcelRowSource) (string, []string, error) {
	table, err := book.Table("", source.Table)
	if err != nil {
		return "", nil, err
	}
	if _, numeric := source.Key.(float64); numeric && source.DateSystem != 0 {
		target := 1900
		if book.Date1904 {
			target = 1904
		}
		if source.DateSystem != target {
			return "", nil, fmt.Errorf("the numeric SUM row key requires the source date system %d, and the target uses %d", source.DateSystem, target)
		}
	}
	key := scalarKey(source.Key)
	row := 0
	columns, err := book.TableCells(ctx, table, append([]string{source.KeyColumn}, source.Columns...), area,
		func(number int, _ []int, fields []ooxml.ExcelCell) error {
			value, err := savedScalar(fields[0])
			if err != nil {
				return fmt.Errorf("SUM key in row %d: %w", number, err)
			}
			if scalarKey(value) != key {
				return nil
			}
			if row != 0 {
				return fmt.Errorf("the SUM source table %q has a duplicate row key", table.Name)
			}
			row = number
			return checkLegacyDateCell(book, &source.DateSystem, value, fields[0])
		})
	if err != nil {
		return "", nil, err
	}
	if row == 0 {
		return "", nil, fmt.Errorf("the SUM source table %q is missing the recorded row key", table.Name)
	}
	refs := make([]string, 0, len(source.Columns))
	for _, column := range columns[1:] {
		cell, err := excelize.CoordinatesToCellName(column, row)
		if err != nil {
			return "", nil, err
		}
		refs = append(refs, cell)
	}
	return table.Sheet, refs, nil
}

func sumTableRange(book *ooxml.Workbook, name, header string) (data.ExcelSelection, error) {
	table, err := book.Table("", name)
	if err != nil {
		return data.ExcelSelection{}, err
	}
	bounds, err := table.Bounds()
	if err != nil {
		return data.ExcelSelection{}, err
	}
	if bounds.FirstRow == bounds.LastRow {
		return data.ExcelSelection{}, fmt.Errorf("the SUM source table %q has no data rows", name)
	}
	tables, err := book.TableHeadings()
	if err != nil {
		return data.ExcelSelection{}, err
	}
	column := 0
	for _, headings := range tables {
		if headings.Sheet != table.Sheet || headings.Name != table.Name {
			continue
		}
		if len(headings.Columns) != bounds.LastColumn-bounds.FirstColumn+1 {
			return data.ExcelSelection{}, fmt.Errorf("the SUM source table %q has inconsistent column bounds", name)
		}
		for index, candidate := range headings.Columns {
			if strings.EqualFold(candidate, header) {
				if column != 0 {
					return data.ExcelSelection{}, fmt.Errorf("the SUM source column %q is ambiguous in table %q", header, name)
				}
				column = bounds.FirstColumn + index
			}
		}
	}
	if column == 0 {
		return data.ExcelSelection{}, fmt.Errorf("the SUM source column %q is missing from table %q", header, name)
	}
	start, err := excelize.CoordinatesToCellName(column, bounds.FirstRow+1)
	if err != nil {
		return data.ExcelSelection{}, err
	}
	end, err := excelize.CoordinatesToCellName(column, bounds.LastRow)
	if err != nil {
		return data.ExcelSelection{}, err
	}
	if start != end {
		start += ":" + end
	}
	return data.ExcelSelection{Worksheet: table.Sheet, Range: start}, nil
}

func (before *savedSum) edit() officecli.Edit {
	dest := before.result.Destination
	return officecli.Edit{
		Command: "set", Path: "/" + dest.Worksheet + "/" + dest.Cell,
		Props: map[string]any{"formula": strings.TrimPrefix(before.result.Formula, "=")},
	}
}

func (before *savedSum) verify(after *savedSum) error {
	want, got := before.result, after.result
	dest := want.Destination
	formula := strings.TrimPrefix(want.Formula, "=")
	if want.Source != got.Source || !slices.Equal(want.SourceCells, got.SourceCells) || dest != got.Destination ||
		want.DestinationName != got.DestinationName || want.Formula != got.Formula || after.cell.Formula == nil ||
		strings.TrimPrefix(*after.cell.Formula, "=") != formula || after.cell.Style != before.cell.Style {
		return fmt.Errorf("readback differed in SUM formula, range, or style at %s!%s", dest.Worksheet, dest.Cell)
	}
	value, err := strconv.ParseFloat(after.cell.Value, 64)
	if err != nil || !data.ValidExcelScalar(value) || (after.cell.Type != "" && after.cell.Type != "n") {
		return fmt.Errorf("OfficeCLI did not save a numeric SUM result at %s!%s", dest.Worksheet, dest.Cell)
	}
	before.result.Value = &value
	return nil
}

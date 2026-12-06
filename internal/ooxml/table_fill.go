package ooxml

import (
	"context"
	"encoding/xml"
	"errors"
	"fmt"
	"os"
	"path"
	"slices"
	"strings"
	"unicode/utf16"

	"github.com/xuri/excelize/v2"

	"officeroutines/internal/staging"
)

// TableFill is a plan against one opened template. Only the table body,
// its totals row, and the metadata for the resized table are changed.
type TableFill struct {
	Table        ExcelTable
	Bounds       ExcelTableBounds
	InputColumns []int
	PreviousRows int

	book      *Workbook
	old       ExcelTableBounds
	rows      [][]ExcelCell
	parts     map[string][]xmlEdit
	removed   map[string]bool
	tablePart string
	filterRef string
	qualified map[string]string
}

type formulaPattern struct {
	formula string
	row     int
}

func (book *Workbook) PlanTableFill(ctx context.Context, name, sheetName string, headers []string, input [][]ExcelCell, area *staging.Area, maxCells int) (*TableFill, error) {
	table, err := book.Table(sheetName, name)
	if err != nil {
		return nil, err
	}
	old, err := table.Bounds()
	if err != nil {
		return nil, err
	}
	width := old.LastColumn - old.FirstColumn + 1
	if old.FirstRow+len(input)+table.Totals > excelize.TotalRows ||
		max(old.LastRow-old.FirstRow, len(input))+table.Totals > maxCells/width {
		return nil, fmt.Errorf("template fill exceeds the %d-cell table update limit", maxCells)
	}
	fill := &TableFill{book: book, Table: table, Bounds: old, old: old, PreviousRows: old.LastRow - old.FirstRow}
	fill.Bounds.LastRow = old.FirstRow + len(input)
	sheet, err := book.worksheet(table.Sheet)
	if err != nil {
		return nil, err
	}
	definitions, err := book.tableDefinitions(sheet)
	if err != nil {
		return nil, err
	}
	var definition tableDefinition
	for _, item := range definitions {
		if item.Name == table.Name || (item.Name == "" && item.DisplayName == table.Name) {
			definition = item
			continue
		}
		bounds, err := (ExcelTable{Range: item.Range}).Bounds()
		if err != nil {
			return nil, err
		}
		if overlaps(bounds, fill.bodyRegion()) {
			return nil, fmt.Errorf("the filled table would overlap %q", item.Name)
		}
	}
	if len(definition.Columns) != width {
		return nil, fmt.Errorf("the named table has inconsistent column metadata")
	}
	allHeaders := make([]string, width)
	seen := make(map[string]bool, width)
	for i, column := range definition.Columns {
		key := strings.ToLower(column.Name)
		if key == "" || seen[key] {
			return nil, fmt.Errorf("the named table needs unique, nonempty headers")
		}
		seen[key] = true
		allHeaders[i] = column.Name
	}
	for _, header := range headers {
		index := slices.Index(allHeaders, header)
		if index < 0 {
			return nil, fmt.Errorf("missing target table header %q", header)
		}
		fill.InputColumns = append(fill.InputColumns, old.FirstColumn+index)
	}
	if err := fill.prepareRows(ctx, definition, input, area); err != nil {
		return nil, err
	}
	if err := fill.checkComments(sheet); err != nil {
		return nil, err
	}
	sheetEdits, err := fill.worksheetEdits(ctx, sheet)
	if err != nil {
		return nil, err
	}
	fill.parts = map[string][]xmlEdit{sheet.part: sheetEdits}
	fill.tablePart = definition.part
	if definition.Filter != nil {
		fill.filterRef = tableRange(fill.Bounds, 0)
	}
	var columnName string
	fill.parts[definition.part], err = editMetadata(book.doc.parts[definition.part], func(token xml.Token, depth int) metadataEdit {
		tag, ok := token.(xml.StartElement)
		if !ok {
			return metadataEdit{}
		}
		switch {
		case tag.Name.Local == "table" && depth == 0:
			setXMLAttribute(&tag, "ref", tableRange(fill.Bounds, table.Totals))
		case tag.Name.Local == "autoFilter" && depth == 1:
			setXMLAttribute(&tag, "ref", fill.filterRef)
		case tag.Name.Local == "tableColumn" && depth == 2:
			columnName = attribute(tag, "", "name")
			return metadataEdit{}
		case tag.Name.Local == "calculatedColumnFormula" && depth == 3:
			if formula := fill.qualified[columnName]; formula != "" {
				return metadataEdit{tag: &tag, text: &formula}
			}
			return metadataEdit{}
		default:
			return metadataEdit{}
		}
		return metadataEdit{tag: &tag}
	})
	if err != nil {
		return nil, err
	}
	fill.removed, err = book.planRecalculation(fill.parts)
	return fill, err
}

func (fill *TableFill) lastRow() int { return fill.Bounds.LastRow + fill.Table.Totals }

func (fill *TableFill) bodyRegion() ExcelTableBounds {
	region := fill.Bounds
	region.FirstRow++
	region.LastRow = max(fill.lastRow(), fill.old.LastRow+fill.Table.Totals)
	return region
}

func (fill *TableFill) prepareRows(ctx context.Context, table tableDefinition, input [][]ExcelCell, area *staging.Area) error {
	region := fill.bodyRegion()
	width := len(table.Columns)
	patterns := make([]formulaPattern, width)
	fill.qualified = make(map[string]string)
	for i, column := range table.Columns {
		if formula := column.Calculated; formula != nil {
			if formula.Array || formula.Text == "" {
				return fmt.Errorf("column %q needs a scalar calculated column formula", column.Name)
			}
			template := strings.TrimPrefix(formula.Text, "=")
			expression, err := qualifyTableRowFormula(template, fill.Table.Name)
			if err != nil {
				return fmt.Errorf("calculated column %q: %w", column.Name, err)
			}
			if expression != template {
				fill.qualified[column.Name] = expression
			}
			patterns[i] = formulaPattern{expression, fill.old.FirstRow + 1}
		}
	}
	headerSeen := false
	oldCells := make([][]ExcelCell, max(0, region.LastRow-region.FirstRow+1))
	err := fill.book.Cells(ctx, fill.Table.Sheet, area, func(number int, cells []ExcelCell) error {
		for i, cell := range cells {
			if cell.FormulaRef != "" {
				ref, err := (ExcelTable{Range: cell.FormulaRef}).Bounds()
				if err != nil {
					return err
				}
				if overlaps(ref, region) && (cell.FormulaType != "shared" || ref.FirstRow < region.FirstRow ||
					ref.LastRow > region.LastRow || ref.FirstColumn < region.FirstColumn || ref.LastColumn > region.LastColumn) {
					return fmt.Errorf("the filled table intersects a formula range at %s", cell.FormulaRef)
				}
			}
			if i+1 < region.FirstColumn || i+1 > region.LastColumn {
				continue
			}
			column := i + 1 - region.FirstColumn
			if number == fill.old.FirstRow && cell.Value != table.Columns[column].Name {
				return fmt.Errorf("header %q differs from the named table", table.Columns[column].Name)
			}
			if number < region.FirstRow || number > region.LastRow {
				continue
			}
			if number > fill.old.LastRow+fill.Table.Totals && (cell.Value != "" || cell.Formula != nil || cell.ValueMetadata != 0) {
				address, _ := excelize.CoordinatesToCellName(i+1, number)
				return fmt.Errorf("the filled table would overwrite %s", address)
			}
			if cell.ValueMetadata != 0 || cell.FormulaType == "array" || cell.FormulaType == "dataTable" {
				return fmt.Errorf("template table has an unsupported computed cell in %q", table.Columns[column].Name)
			}
			if number <= fill.old.LastRow && cell.Formula != nil && patterns[column].formula == "" && *cell.Formula != "" {
				expression, err := qualifyTableRowFormula(*cell.Formula, fill.Table.Name)
				if err != nil {
					return fmt.Errorf("calculated column %q: %w", table.Columns[column].Name, err)
				}
				patterns[column] = formulaPattern{expression, number}
			}
			index := number - region.FirstRow
			if oldCells[index] == nil {
				oldCells[index] = make([]ExcelCell, width)
			}
			oldCells[index][column] = cell
		}
		if number == fill.old.FirstRow {
			if len(cells) < region.LastColumn {
				return fmt.Errorf("the named table header is incomplete")
			}
			headerSeen = true
		}
		return nil
	})
	if err != nil {
		return err
	}
	if !headerSeen {
		return fmt.Errorf("the named table header is missing")
	}
	for _, column := range fill.InputColumns {
		if patterns[column-region.FirstColumn].formula != "" {
			return fmt.Errorf("input would replace the calculated column %q", table.Columns[column-region.FirstColumn].Name)
		}
	}
	fill.rows = make([][]ExcelCell, 0, len(input)+fill.Table.Totals)
	for i, record := range input {
		if err := ctx.Err(); err != nil {
			return err
		}
		if len(record) != len(fill.InputColumns) {
			return fmt.Errorf("invalid number of mapped input values")
		}
		row := make([]ExcelCell, width)
		for column, pattern := range patterns {
			if fill.PreviousRows > 0 && oldCells[0] != nil {
				row[column].Style = oldCells[0][column].Style
			}
			if oldCells[i] != nil && (i < fill.PreviousRows || (i >= fill.PreviousRows+fill.Table.Totals && oldCells[i][column].Style != 0)) {
				row[column].Style = oldCells[i][column].Style
			}
			if pattern.formula != "" {
				formula, err := copyFormulaDown(pattern.formula, region.FirstRow+i-pattern.row)
				if err != nil {
					return fmt.Errorf("calculated column %q: %w", table.Columns[column].Name, err)
				}
				row[column].Formula = &formula
			}
		}
		for j, inputCell := range record {
			if err := checkFillValue(inputCell); err != nil {
				return err
			}
			column := fill.InputColumns[j] - region.FirstColumn
			row[column].Type, row[column].Value = inputCell.Type, inputCell.Value
		}
		fill.rows = append(fill.rows, row)
	}
	for i := range fill.Table.Totals {
		row := oldCells[fill.PreviousRows+i]
		if row == nil {
			row = make([]ExcelCell, width)
		}
		for column := range row {
			cell := &row[column]
			if cell.Formula != nil {
				formula, err := fill.moveTotalFormula(*cell.Formula)
				if err != nil {
					return fmt.Errorf("totals in %q: %w", table.Columns[column].Name, err)
				}
				*cell = ExcelCell{Style: cell.Style, Formula: &formula}
				continue
			}
			switch cell.Type {
			case "s", "str", "inlineStr":
				cell.Type = "inlineStr"
			case "":
				if cell.Value != "" {
					cell.Type = "n"
				}
			}
		}
		fill.rows = append(fill.rows, row)
	}
	return nil
}

func checkFillValue(cell ExcelCell) error {
	if cell.Type != "" && cell.Type != "n" && cell.Type != "b" && cell.Type != "inlineStr" {
		return fmt.Errorf("unsupported template cell type %q", cell.Type)
	}
	if cell.Type == "inlineStr" && len(cell.Value) > 32_767 {
		length := 0
		for _, r := range cell.Value {
			length += utf16.RuneLen(r)
		}
		if length > 32_767 {
			return fmt.Errorf("a template cell exceeds Excel's 32767 character limit")
		}
	}
	return nil
}

func (fill *TableFill) checkComments(sheet worksheet) error {
	links, err := fill.book.doc.relationships(sheet.part)
	if err != nil {
		return err
	}
	for _, link := range links {
		if !strings.HasSuffix(link.kind, "/comments") && !strings.HasSuffix(link.kind, "/threadedComment") {
			continue
		}
		var comments struct {
			Legacy []struct {
				Ref string `xml:"ref,attr"`
			} `xml:"commentList>comment"`
			Threaded []struct {
				Ref string `xml:"ref,attr"`
			} `xml:"threadedComment"`
		}
		if err := fill.book.doc.decode(link.part, &comments); err != nil {
			return err
		}
		for _, comment := range append(comments.Legacy, comments.Threaded...) {
			if err := fill.checkReference("comment", comment.Ref); err != nil {
				return err
			}
		}
	}
	return nil
}

func (book *Workbook) planRecalculation(parts map[string][]xmlEdit) (map[string]bool, error) {
	var root xml.Name
	applied := false
	tail := []string{"oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"}
	edits, err := editMetadata(book.doc.parts[book.part], func(token xml.Token, depth int) metadataEdit {
		switch tag := token.(type) {
		case xml.StartElement:
			if depth == 0 {
				root = tag.Name
			}
			if depth == 1 && tag.Name.Local == "calcPr" {
				setXMLAttribute(&tag, "fullCalcOnLoad", "1")
				applied = true
				return metadataEdit{tag: &tag}
			}
			if depth != 1 || !slices.Contains(tail, tag.Name.Local) {
				return metadataEdit{}
			}
		case xml.EndElement:
			if depth != 0 || tag.Name != root {
				return metadataEdit{}
			}
		default:
			return metadataEdit{}
		}
		if applied {
			return metadataEdit{}
		}
		applied = true
		tag := xml.StartElement{Name: xml.Name{Space: root.Space, Local: "calcPr"}}
		setXMLAttribute(&tag, "fullCalcOnLoad", "1")
		return metadataEdit{before: xmlTag(tag, true)}
	})
	if err != nil {
		return nil, err
	}
	parts[book.part] = edits
	removed := make(map[string]bool)
	for _, link := range book.links {
		if strings.HasSuffix(link.kind, "/calcChain") {
			removed[link.part] = true
		}
	}
	if len(removed) == 0 {
		return removed, nil
	}
	rels := path.Join(path.Dir(book.part), "_rels", path.Base(book.part)+".rels")
	parts[rels], err = editMetadata(book.doc.parts[rels], func(token xml.Token, depth int) metadataEdit {
		start, ok := token.(xml.StartElement)
		return metadataEdit{remove: ok && depth == 1 && start.Name.Local == "Relationship" &&
			strings.HasSuffix(attribute(start, "", "Type"), "/calcChain")}
	})
	if err != nil {
		return nil, err
	}
	parts["[Content_Types].xml"], err = editMetadata(book.doc.parts["[Content_Types].xml"], func(token xml.Token, depth int) metadataEdit {
		start, ok := token.(xml.StartElement)
		return metadataEdit{remove: ok && depth == 1 && start.Name.Local == "Override" &&
			removed[strings.TrimPrefix(attribute(start, "", "PartName"), "/")]}
	})
	return removed, err
}

func (fill *TableFill) Write(ctx context.Context, destination string, area *staging.Area) error {
	file, err := os.OpenFile(destination, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o600)
	if err != nil {
		return err
	}
	err = writeEditedWorkbook(ctx, fill.book.doc, file, fill.parts, fill.removed)
	if err := errors.Join(err, file.Close()); err != nil {
		return err
	}
	return fill.Verify(ctx, destination, area)
}

func (fill *TableFill) Verify(ctx context.Context, destination string, area *staging.Area) error {
	file, err := os.Open(destination)
	if err != nil {
		return err
	}
	defer file.Close()
	info, err := file.Stat()
	if err != nil {
		return err
	}
	book, err := OpenWorkbook(file, info.Size())
	if err != nil {
		return err
	}
	defer book.Close()
	table, err := book.Table(fill.Table.Sheet, fill.Table.Name)
	if err != nil {
		return err
	}
	if table.Totals != fill.Table.Totals || table.Range != tableRange(fill.Bounds, table.Totals) {
		return fmt.Errorf("filled table range did not verify")
	}
	var metadata tableDefinition
	if err := book.doc.decode(fill.tablePart, &metadata); err != nil {
		return err
	}
	if fill.filterRef != "" && (metadata.Filter == nil || metadata.Filter.Ref != fill.filterRef) {
		return fmt.Errorf("filled table filter range did not verify")
	}
	for _, column := range metadata.Columns {
		if formula := fill.qualified[column.Name]; formula != "" &&
			(column.Calculated == nil || column.Calculated.Text != formula) {
			return fmt.Errorf("filled calculated column %q did not verify", column.Name)
		}
	}
	region := fill.bodyRegion()
	verified := 0
	err = book.Cells(ctx, table.Sheet, area, func(number int, cells []ExcelCell) error {
		if number < region.FirstRow || number > region.LastRow {
			return nil
		}
		row := number - region.FirstRow
		for i := region.FirstColumn; i <= region.LastColumn; i++ {
			var actual, expected ExcelCell
			if i <= len(cells) {
				actual = cells[i-1]
			}
			if row < len(fill.rows) {
				expected = fill.rows[row][i-region.FirstColumn]
			}
			sameFormula := (actual.Formula == nil && expected.Formula == nil) ||
				(actual.Formula != nil && expected.Formula != nil && *actual.Formula == *expected.Formula)
			if actual.Value != expected.Value || actual.Type != expected.Type || actual.Style != expected.Style || !sameFormula {
				address, _ := excelize.CoordinatesToCellName(i, number)
				return fmt.Errorf("filled table cell %s did not verify", address)
			}
		}
		verified++
		return nil
	})
	if err != nil {
		return err
	}
	if verified < len(fill.rows) {
		return fmt.Errorf("filled table rows are incomplete")
	}
	return nil
}

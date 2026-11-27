package ooxml

import (
	"fmt"
	"regexp"
	"strconv"
	"strings"

	"github.com/xuri/efp"
	"github.com/xuri/excelize/v2"
)

var rowReference = regexp.MustCompile(`^(\$?[A-Za-z]{1,3})(\$?)([1-9][0-9]{0,6})$`)

type formulaCell struct {
	column   string
	absolute string
	row      int
}

func readFormulaCell(address string) (formulaCell, bool) {
	match := rowReference.FindStringSubmatch(address)
	if len(match) == 0 {
		return formulaCell{}, false
	}
	row, _ := strconv.Atoi(match[3])
	col, err := excelize.ColumnNameToNumber(strings.TrimPrefix(match[1], "$"))
	return formulaCell{match[1], match[2], row}, err == nil && col <= excelize.MaxColumns && row <= excelize.TotalRows
}

func (cell formulaCell) address() string { return cell.column + cell.absolute + strconv.Itoa(cell.row) }

// rewriteFormulaRanges uses the Excel parser so text literals and table
// column names such as "Q1" are never mistaken for A1 references.
func rewriteFormulaRanges(formula string, rewrite func(string, string) (string, error)) (string, error) {
	parser := efp.ExcelParser()
	var result strings.Builder
	changed := false
	unsupported := false
	for _, token := range parser.Parse(formula) {
		switch token.TType {
		case efp.TokenTypeUnknown:
			unsupported = true
		case efp.TokenTypeFunction, efp.TokenTypeSubexpression:
			if token.TValue == "ARRAY" || token.TValue == "ARRAYROW" {
				unsupported = true
			}
			if token.TSubType == efp.TokenSubTypeStart {
				result.WriteString(token.TValue + "(")
			} else {
				result.WriteByte(')')
			}
		case efp.TokenTypeOperand:
			switch token.TSubType {
			case efp.TokenSubTypeText:
				result.WriteString("\"" + strings.ReplaceAll(token.TValue, "\"", "\"\"") + "\"")
			case efp.TokenSubTypeRange:
				prefix, address := formulaRange(token.TValue)
				replacement, err := rewrite(prefix, address)
				if err != nil {
					return "", err
				}
				changed = changed || replacement != address
				result.WriteString(prefix + replacement)
			default:
				result.WriteString(token.TValue)
			}
		default:
			result.WriteString(token.TValue)
		}
	}
	if unsupported {
		return "", fmt.Errorf("cannot resize template formula %q", formula)
	}
	if !changed {
		return formula, nil
	}
	return result.String(), nil
}

func formulaRange(operand string) (prefix, address string) {
	bang := strings.LastIndexByte(operand, '!')
	if bang < 0 || strings.ContainsAny(operand[bang+1:], "[]") {
		return "", operand
	}
	sheet := operand[:bang]
	if strings.ContainsAny(sheet, " '[]-.:&") {
		sheet = "'" + strings.ReplaceAll(sheet, "'", "''") + "'"
	}
	return sheet + "!", operand[bang+1:]
}

// Excel's formula bar accepts [@Column] inside a table. Write the qualified
// form to workbook parts so the row context survives opening the XLSX.
func qualifyTableRowFormula(formula, table string) (string, error) {
	if !strings.Contains(formula, "[@") {
		return formula, nil
	}
	return rewriteFormulaRanges(formula, func(prefix, address string) (string, error) {
		start := strings.Index(address, "[@")
		if prefix != "" || start < 0 || !strings.HasSuffix(address, "]") {
			return address, nil
		}
		tableName := address[:start]
		if tableName == "" {
			tableName = table
		}
		columns := address[start+2 : len(address)-1]
		if columns == "" || strings.Contains(columns, "]:[@") {
			return "", fmt.Errorf("use a qualified table reference for %q", address)
		}
		if !strings.HasPrefix(columns, "[") {
			columns = "[" + columns + "]"
		}
		return tableName + "[[#This Row]," + columns + "]", nil
	})
}

func copyFormulaDown(formula string, distance int) (string, error) {
	if distance == 0 {
		return formula, nil
	}
	return rewriteFormulaRanges(formula, func(_, address string) (string, error) {
		if strings.ContainsAny(address, "[]") {
			return address, nil
		}
		parts := strings.Split(address, ":")
		for i, part := range parts {
			ref, ok := readFormulaCell(part)
			if !ok || ref.absolute != "" {
				continue
			}
			ref.row += distance
			if ref.row < 1 || ref.row > excelize.TotalRows {
				return "", fmt.Errorf("calculated column formula would refer outside the worksheet")
			}
			parts[i] = ref.address()
		}
		return strings.Join(parts, ":"), nil
	})
}

func (fill *TableFill) moveTotalFormula(formula string) (string, error) {
	if fill.Bounds.LastRow == fill.old.LastRow {
		return formula, nil
	}
	return rewriteFormulaRanges(formula, func(prefix, address string) (string, error) {
		if prefix != "" {
			name := strings.TrimSuffix(prefix, "!")
			if strings.HasPrefix(name, "'") && strings.HasSuffix(name, "'") {
				name = strings.ReplaceAll(name[1:len(name)-1], "''", "'")
			}
			if !strings.EqualFold(name, fill.Table.Sheet) {
				return address, nil
			}
		}
		head, tail, _ := strings.Cut(address, ":")
		first, starts := readFormulaCell(head)
		last, ends := readFormulaCell(tail)
		// Ordinary totals often reference the entire old body range.
		// Structured references already resize with the table.
		if !starts || first.row != fill.old.FirstRow+1 {
			return address, nil
		}
		if tail == "" && fill.old.LastRow == first.row {
			last, ends = first, true
		}
		if !ends || last.row != fill.old.LastRow {
			return address, nil
		}
		firstColumn, _ := excelize.ColumnNameToNumber(strings.TrimPrefix(first.column, "$"))
		lastColumn, _ := excelize.ColumnNameToNumber(strings.TrimPrefix(last.column, "$"))
		if firstColumn < fill.old.FirstColumn || lastColumn > fill.old.LastColumn {
			return address, nil
		}
		if fill.Bounds.LastRow == fill.Bounds.FirstRow {
			return "", fmt.Errorf("an empty result needs a structured table reference in the totals formula")
		}
		last.row = fill.Bounds.LastRow
		return first.address() + ":" + last.address(), nil
	})
}

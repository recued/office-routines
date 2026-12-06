package ooxml

import (
	"archive/zip"
	"context"
	"fmt"
	"io"
	"os"
	"path"
	"sort"
	"strings"

	"github.com/xuri/excelize/v2"
	"officeroutines/internal/staging"
)

type ExcelTable struct {
	Name   string
	Sheet  string
	Range  string
	Totals int
}

type ExcelTableBounds struct {
	FirstRow, LastRow       int
	FirstColumn, LastColumn int
}

// Bounds includes the header and excludes the totals row.
func (table ExcelTable) Bounds() (ExcelTableBounds, error) {
	start, end, ok := strings.Cut(table.Range, ":")
	if !ok {
		end = start
	}
	firstColumn, firstRow, err := excelize.CellNameToCoordinates(start)
	if err != nil {
		return ExcelTableBounds{}, err
	}
	lastColumn, lastRow, err := excelize.CellNameToCoordinates(end)
	if err != nil {
		return ExcelTableBounds{}, err
	}
	lastRow -= table.Totals
	if lastRow < firstRow || lastColumn < firstColumn || lastColumn > excelize.MaxColumns || lastRow > excelize.TotalRows {
		return ExcelTableBounds{}, fmt.Errorf("invalid bounds for table range %s", table.Range)
	}
	return ExcelTableBounds{firstRow, lastRow, firstColumn, lastColumn}, nil
}

type tableDefinition struct {
	part        string
	Name        string        `xml:"name,attr"`
	DisplayName string        `xml:"displayName,attr"`
	Range       string        `xml:"ref,attr"`
	Headers     *int          `xml:"headerRowCount,attr"`
	Totals      int           `xml:"totalsRowCount,attr"`
	Columns     []tableColumn `xml:"tableColumns>tableColumn"`
	Filter      *struct {
		Ref string `xml:"ref,attr"`
	} `xml:"autoFilter"`
}

type tableColumn struct {
	Name       string        `xml:"name,attr"`
	Calculated *tableFormula `xml:"calculatedColumnFormula"`
}

type tableFormula struct {
	Text  string `xml:",chardata"`
	Array bool   `xml:"array,attr"`
}

type ExcelTableHeadings struct {
	Name       string   `json:"name"`
	Sheet      string   `json:"sheet"`
	Columns    []string `json:"columns"`
	Calculated []string `json:"calculated,omitempty"`
}

type worksheet struct {
	name string
	part string
}

// Workbook retains only ZIP and workbook metadata until a requested sheet
// is streamed. The caller owns the source ReaderAt.
type Workbook struct {
	doc        *document
	part       string
	links      relationships
	images     *excelImageIndex
	sheets     []worksheet
	names      []definedName
	tables     map[string][]tableDefinition
	sharedPart string
	shared     *sharedStrings
	dateStyles map[int]bool
	Date1904   bool
}

func OpenWorkbook(file io.ReaderAt, size int64) (*Workbook, error) {
	archive, err := zip.NewReader(file, size)
	if err != nil {
		return nil, err
	}
	doc, err := indexParts(archive.File)
	if err != nil {
		return nil, err
	}
	doc.decodeLimit = staging.RecordBytes
	workbook := "xl/workbook.xml"
	if doc.parts["_rels/.rels"] != nil {
		links, err := doc.relationships("")
		if err != nil {
			return nil, err
		}
		for _, link := range links {
			if strings.HasSuffix(link.kind, "/officeDocument") {
				workbook = link.part
				break
			}
		}
	}
	var metadata struct {
		Properties struct {
			Date1904 bool `xml:"date1904,attr"`
		} `xml:"workbookPr"`
		Sheets []struct {
			Name string `xml:"name,attr"`
			Ref  string `xml:"id,attr"`
		} `xml:"sheets>sheet"`
		Names []definedName `xml:"definedNames>definedName"`
	}
	if err := doc.decode(workbook, &metadata); err != nil {
		return nil, err
	}
	links, err := doc.relationships(workbook)
	if err != nil {
		return nil, err
	}
	book := &Workbook{doc: doc, part: workbook, links: links, names: metadata.Names,
		Date1904: metadata.Properties.Date1904, tables: make(map[string][]tableDefinition)}
	for _, sheet := range metadata.Sheets {
		if link, ok := links[sheet.Ref]; ok && strings.HasSuffix(link.kind, "/worksheet") {
			book.sheets = append(book.sheets, worksheet{name: sheet.Name, part: link.part})
		}
	}
	for _, link := range links {
		if strings.HasSuffix(link.kind, "/sharedStrings") {
			book.sharedPart = link.part
			break
		}
	}
	return book, nil
}

func (book *Workbook) Close() error {
	if book.shared == nil {
		return nil
	}
	return book.shared.close()
}

// TableHeadings lists named tables using their stored metadata.
func (book *Workbook) TableHeadings() ([]ExcelTableHeadings, error) {
	result := []ExcelTableHeadings{}
	for _, sheet := range book.sheets {
		tables, err := book.tableDefinitions(sheet)
		if err != nil {
			return nil, err
		}
		for _, table := range tables {
			if (table.Headers != nil && *table.Headers != 1) || len(table.Columns) == 0 {
				continue
			}
			name := table.Name
			if name == "" {
				name = table.DisplayName
			}
			entry := ExcelTableHeadings{Name: name, Sheet: sheet.name, Columns: make([]string, len(table.Columns))}
			for i, column := range table.Columns {
				entry.Columns[i] = column.Name
				if column.Calculated != nil {
					entry.Calculated = append(entry.Calculated, column.Name)
				}
			}
			result = append(result, entry)
		}
	}
	sort.Slice(result, func(i, j int) bool {
		if result[i].Sheet == result[j].Sheet {
			return result[i].Name < result[j].Name
		}
		return result[i].Sheet < result[j].Sheet
	})
	return result, nil
}

func (book *Workbook) Sheet(name string) (string, error) {
	sheet, err := book.worksheet(name)
	return sheet.name, err
}

// SheetNames returns worksheets in workbook order.
func (book *Workbook) SheetNames() []string {
	names := make([]string, len(book.sheets))
	for i, sheet := range book.sheets {
		names[i] = sheet.name
	}
	return names
}

func (book *Workbook) worksheet(name string) (worksheet, error) {
	for _, sheet := range book.sheets {
		if strings.EqualFold(sheet.name, name) {
			return sheet, nil
		}
	}
	return worksheet{}, fmt.Errorf("Excel worksheet %q is missing", name)
}

func (book *Workbook) Table(sheet, name string) (ExcelTable, error) {
	var found ExcelTable
	for _, worksheet := range book.sheets {
		if sheet != "" && !strings.EqualFold(worksheet.name, sheet) {
			continue
		}
		tables, err := book.tableDefinitions(worksheet)
		if err != nil {
			return found, err
		}
		for _, table := range tables {
			if !strings.EqualFold(table.Name, name) && !strings.EqualFold(table.DisplayName, name) {
				continue
			}
			if found.Sheet != "" {
				return found, fmt.Errorf("named Excel table %q is ambiguous", name)
			}
			if (table.Headers != nil && *table.Headers != 1) || table.Totals < 0 {
				return found, fmt.Errorf("named Excel table %q requires one header row and valid bounds", name)
			}
			name := table.Name
			if name == "" {
				name = table.DisplayName
			}
			found = ExcelTable{Name: name, Sheet: worksheet.name, Range: table.Range, Totals: table.Totals}
		}
	}
	if found.Sheet == "" {
		return found, fmt.Errorf("named Excel table %q is missing", name)
	}
	return found, nil
}

// TableCells streams the requested headers from the data rows of a named
// table. Column coordinates are one-based worksheet column numbers.
func (book *Workbook) TableCells(ctx context.Context, table ExcelTable, headers []string, area *staging.Area,
	visit func(int, []int, []ExcelCell) error) ([]int, error) {
	window, err := table.Bounds()
	if err != nil {
		return nil, err
	}
	var positions []int
	fields := make([]ExcelCell, len(headers))
	err = book.Cells(ctx, table.Sheet, area, func(number int, cells []ExcelCell) error {
		if number == window.FirstRow {
			indexes := make(map[string]int)
			for index := window.FirstColumn; index <= min(window.LastColumn, len(cells)); index++ {
				header := cells[index-1].Value
				if indexes[header] != 0 {
					return fmt.Errorf("duplicate target table header %q", header)
				}
				indexes[header] = index
			}
			for _, header := range headers {
				index := indexes[header]
				if index == 0 {
					return fmt.Errorf("missing target table header %q", header)
				}
				positions = append(positions, index)
			}
		}
		if number <= window.FirstRow || number > window.LastRow {
			return nil
		}
		for i, index := range positions {
			fields[i] = ExcelCell{}
			if index <= len(cells) {
				fields[i] = cells[index-1]
			}
		}
		return visit(number, positions, fields)
	})
	if err == nil && len(positions) == 0 {
		err = fmt.Errorf("target table header row is missing")
	}
	return positions, err
}

func (book *Workbook) tableDefinitions(sheet worksheet) ([]tableDefinition, error) {
	if tables, found := book.tables[sheet.name]; found {
		return tables, nil
	}
	var tables []tableDefinition
	relsPart := path.Join(path.Dir(sheet.part), "_rels", path.Base(sheet.part)+".rels")
	if book.doc.parts[relsPart] != nil {
		links, err := book.doc.relationships(sheet.part)
		if err != nil {
			return nil, err
		}
		for _, link := range links {
			if !strings.HasSuffix(link.kind, "/table") {
				continue
			}
			var table tableDefinition
			if err := book.doc.decode(link.part, &table); err != nil {
				return nil, err
			}
			table.part = link.part
			tables = append(tables, table)
		}
	}
	book.tables[sheet.name] = tables
	return tables, nil
}

func FindExcelTable(file, sheet, name string) (ExcelTable, error) {
	f, err := os.Open(file)
	if err != nil {
		return ExcelTable{}, err
	}
	defer f.Close()
	info, err := f.Stat()
	if err != nil {
		return ExcelTable{}, err
	}
	book, err := OpenWorkbook(f, info.Size())
	if err != nil {
		return ExcelTable{}, err
	}
	return book.Table(sheet, name)
}

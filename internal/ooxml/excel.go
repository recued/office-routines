package ooxml

import (
	"archive/zip"
	"encoding/xml"
	"fmt"
	"io"
	"path"
	"strings"
)

type ExcelTable struct {
	Sheet  string
	Range  string
	Totals int
}

// FindExcelTable resolves the table through its worksheet's relationships.
// It reads metadata parts while the data reader streams worksheet rows.
func FindExcelTable(file, sheet, name string) (ExcelTable, error) {
	doc, err := open(file)
	if err != nil {
		return ExcelTable{}, err
	}
	defer doc.file.Close()
	return doc.findExcelTable(sheet, name)
}

// FindExcelTableIn resolves table metadata in an already captured workbook.
func FindExcelTableIn(file io.ReaderAt, size int64, sheet, name string) (ExcelTable, error) {
	archive, err := zip.NewReader(file, size)
	if err != nil {
		return ExcelTable{}, err
	}
	doc, err := indexParts(archive.File)
	if err != nil {
		return ExcelTable{}, err
	}
	return doc.findExcelTable(sheet, name)
}

func (doc *document) findExcelTable(sheet, name string) (ExcelTable, error) {
	var result ExcelTable
	const workbook = "xl/workbook.xml"
	var book struct {
		Sheets []struct {
			Name string `xml:"name,attr"`
			Ref  string `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships id,attr"`
		} `xml:"sheets>sheet"`
	}
	if err := doc.decode(workbook, &book); err != nil {
		return result, err
	}
	links, err := doc.relationships(workbook)
	if err != nil {
		return result, err
	}
	for _, worksheet := range book.Sheets {
		if sheet != "" && !strings.EqualFold(worksheet.Name, sheet) {
			continue
		}
		part, err := links.target(worksheet.Ref)
		if err != nil {
			return result, err
		}
		relsPart := path.Join(path.Dir(part), "_rels", path.Base(part)+".rels")
		if _, exists := doc.parts[relsPart]; !exists {
			continue
		}
		rels, err := doc.relationships(part)
		if err != nil {
			return result, err
		}
		for _, link := range rels {
			if !strings.HasSuffix(link.kind, "/table") {
				continue
			}
			var table struct {
				XMLName     xml.Name `xml:"table"`
				Name        string   `xml:"name,attr"`
				DisplayName string   `xml:"displayName,attr"`
				Range       string   `xml:"ref,attr"`
				Headers     *int     `xml:"headerRowCount,attr"`
				Totals      int      `xml:"totalsRowCount,attr"`
			}
			if err := doc.decode(link.part, &table); err != nil {
				return result, err
			}
			if !strings.EqualFold(table.Name, name) && !strings.EqualFold(table.DisplayName, name) {
				continue
			}
			if result.Sheet != "" {
				return result, fmt.Errorf("named Excel table %q is ambiguous", name)
			}
			if (table.Headers != nil && *table.Headers != 1) || table.Totals < 0 {
				return result, fmt.Errorf("named Excel table %q requires one header row and valid bounds", name)
			}
			result = ExcelTable{Sheet: worksheet.Name, Range: table.Range, Totals: table.Totals}
		}
	}
	if result.Sheet == "" {
		return result, fmt.Errorf("named Excel table %q is missing", name)
	}
	return result, nil
}

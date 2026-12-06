package ooxml

import (
	"fmt"
	"regexp"
	"strings"
)

type definedName struct {
	Name         string  `xml:"name,attr"`
	LocalSheetID *string `xml:"localSheetId,attr"`
	Reference    string  `xml:",chardata"`
}

var (
	absoluteCell    = regexp.MustCompile(`^\$[A-Za-z]{1,3}\$[1-9][0-9]{0,6}$`)
	quotedSheet     = regexp.MustCompile(`^'([^']|'')+'$`)
	plainSheetToken = regexp.MustCompile(`^[\p{L}\p{M}\p{N}_.]+$`)
)

// NamedCell resolves a workbook-scoped name with a fixed, local single-cell
// reference. Formula bodies are read as references without evaluation.
func (book *Workbook) NamedCell(name string) (sheet, cell string, err error) {
	var match *definedName
	for i := range book.names {
		item := &book.names[i]
		if item.LocalSheetID != nil || !strings.EqualFold(item.Name, name) {
			continue
		}
		if match != nil {
			return "", "", fmt.Errorf("workbook name %q is ambiguous", name)
		}
		match = item
	}
	if match == nil {
		return "", "", fmt.Errorf("workbook name %q is missing", name)
	}
	reference := strings.TrimSpace(strings.TrimPrefix(strings.TrimSpace(match.Reference), "="))
	if end := strings.LastIndexByte(reference, '!'); end > 0 {
		sheetToken := reference[:end]
		first, last, span := strings.Cut(reference[end+1:], ":")
		if absoluteCell.MatchString(first) && (!span || strings.EqualFold(first, last)) {
			switch {
			case quotedSheet.MatchString(sheetToken):
				sheet = strings.ReplaceAll(sheetToken[1:len(sheetToken)-1], "''", "'")
			case plainSheetToken.MatchString(sheetToken):
				sheet = sheetToken
			}
			if sheet != "" && !strings.ContainsAny(sheet, "[]:") {
				sheet, err = book.Sheet(sheet)
				if err != nil {
					return "", "", fmt.Errorf("workbook name %q: %w", name, err)
				}
				return sheet, strings.ToUpper(strings.ReplaceAll(first, "$", "")), nil
			}
		}
	}
	return "", "", fmt.Errorf("workbook name %q must refer to one absolute cell in this workbook", name)
}

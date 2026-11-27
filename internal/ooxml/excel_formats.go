package ooxml

import (
	"fmt"
	"regexp"
	"strings"
)

var formatLiterals = regexp.MustCompile(`"[^"]*"|\\.|[_*].|\[[^\]]*\]`)

// IsDateStyle identifies a date or time number format. It is used when an
// older recipe carries a raw Excel number without its source date system.
func (book *Workbook) IsDateStyle(style int) (bool, error) {
	if book.dateStyles == nil {
		if err := book.loadDateStyles(); err != nil {
			return false, err
		}
	}
	date, found := book.dateStyles[style]
	if !found {
		return false, fmt.Errorf("saved Excel cell has unknown style %d", style)
	}
	return date, nil
}

func (book *Workbook) loadDateStyles() error {
	styles := map[int]bool{0: false}
	for _, link := range book.links {
		if !strings.HasSuffix(link.kind, "/styles") {
			continue
		}
		var metadata struct {
			Formats []struct {
				ID   int    `xml:"numFmtId,attr"`
				Code string `xml:"formatCode,attr"`
			} `xml:"numFmts>numFmt"`
			Cells []struct {
				Format int `xml:"numFmtId,attr"`
			} `xml:"cellXfs>xf"`
		}
		if err := book.doc.decode(link.part, &metadata); err != nil {
			return err
		}
		custom := make(map[int]bool, len(metadata.Formats))
		for _, format := range metadata.Formats {
			code := strings.ToLower(format.Code)
			custom[format.ID] = strings.ContainsAny(formatLiterals.ReplaceAllString(code, ""), "ymdhs") ||
				strings.Contains(code, "[$-f800]") || strings.Contains(code, "[$-f400]")
		}
		for index, cell := range metadata.Cells {
			id := cell.Format
			if date, exists := custom[id]; exists {
				styles[index] = date
				continue
			}
			styles[index] = id >= 14 && id <= 22 || id >= 27 && id <= 36 || id >= 45 && id <= 47 ||
				id >= 50 && id <= 58 || id >= 71 && id <= 81
		}
		break
	}
	book.dateStyles = styles
	return nil
}

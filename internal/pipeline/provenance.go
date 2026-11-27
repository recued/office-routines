package pipeline

import (
	"path/filepath"
	"slices"

	"officeroutines/internal/data"
)

// Provenance names optional data columns assembled from each input row's origin.
type Provenance struct {
	File     string `json:"file,omitempty"`
	Workbook string `json:"workbook,omitempty"`
	Sheet    string `json:"sheet,omitempty"`
	Table    string `json:"table,omitempty"`
	Row      string `json:"row,omitempty"`
}

type rowOrigin struct {
	fields   Provenance
	file     string
	workbook string
}

func (p Provenance) schema(columns []Column) []Column {
	if p == (Provenance{}) {
		return columns
	}
	result := slices.Clone(columns)
	for _, field := range []string{p.File, p.Workbook, p.Sheet, p.Table} {
		if field != "" {
			result = append(result, Column{Name: field, Type: "text", Nullable: true})
		}
	}
	if p.Row != "" {
		result = append(result, Column{Name: p.Row, Type: "integer"})
	}
	return result
}

func (origin rowOrigin) values(dest []any, row int, format data.Format) {
	p := origin.fields
	for _, field := range []struct{ name, value string }{
		{p.File, origin.file}, {p.Workbook, origin.workbook}, {p.Sheet, format.Sheet}, {p.Table, format.Table},
	} {
		if field.name == "" {
			continue
		}
		dest[0] = nil
		if field.value != "" {
			dest[0] = field.value
		}
		dest = dest[1:]
	}
	if p.Row != "" {
		dest[0] = int64(row + format.RowOffset)
	}
}

func provenancePath(root, file string) string {
	if relative, err := filepath.Rel(root, file); err == nil && filepath.IsLocal(relative) {
		return filepath.ToSlash(relative)
	}
	return filepath.ToSlash(file)
}

package jobs

import (
	"fmt"
	"slices"

	"officeroutines/internal/ooxml"
)

func wordColumns(table *ooxml.Table, names ...string) ([]int, error) {
	if len(table.Rows) == 0 {
		return nil, fmt.Errorf("target Word table is missing a header row")
	}
	cells := table.Rows[0].Cells
	indexes := make([]int, 0, len(names))
	for _, name := range names {
		if name == "" {
			return nil, fmt.Errorf("target Word column name is required")
		}
		index := -1
		for i, cell := range cells {
			if cell.Text() == name {
				if index >= 0 {
					return nil, fmt.Errorf("duplicate Word column %q", name)
				}
				index = i
			}
		}
		if index < 0 {
			return nil, fmt.Errorf("Word column %q is missing", name)
		}
		if slices.Contains(indexes, index) {
			return nil, fmt.Errorf("Word column %q is bound twice", name)
		}
		indexes = append(indexes, index)
	}
	return indexes, nil
}

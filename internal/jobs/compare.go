package jobs

import (
	"context"
	"fmt"
	"math"
	"slices"
	"strings"

	"officeroutines/internal/data"
)

const maxExcelInteger int64 = 999_999_999_999_999

var compareHeader = []any{"Order ID", "Ordered", "Shipped", "Outstanding", "Status"}

type Comparison struct {
	Version   int      `json:"version"`
	Kind      string   `json:"kind"`
	Master    Source   `json:"master"`
	Shipments []Source `json:"shipments"`
	Output    string   `json:"output"`
}

type Source struct {
	InputTable
	Key      string `json:"key_column"`
	Quantity string `json:"quantity_column"`
}

type quantity struct {
	key   string
	units int64
}

// compare reads each workbook or CSV once and sorts the result by order key.
func compare(ctx context.Context, reader *data.Reader, directory string, spec Comparison) ([][]any, error) {
	sources := append([]Source{spec.Master}, spec.Shipments...)
	loaded := make(map[Source]*[]quantity)
	var projections []data.Projection
	for i, source := range sources {
		if source.File == "" || source.Key == "" || source.Quantity == "" ||
			source.Key == source.Quantity {
			return nil, fmt.Errorf("each source needs a file and two distinct named columns")
		}
		path, err := data.CanonicalPath(relativeTo(directory, source.File))
		if err != nil {
			return nil, err
		}
		source.File = path
		sources[i] = source
		if _, found := loaded[source]; found {
			continue
		}
		var rows []quantity
		loaded[source] = &rows
		projections = append(projections, data.Projection{
			Selection: data.Selection{Path: source.File, Sheet: source.Sheet}, Columns: []string{source.Key, source.Quantity},
			Visit: func(_ int, fields []string, _ data.Format) error {
				if strings.TrimSpace(fields[0]) == "" {
					return fmt.Errorf("empty key in %q", source.Key)
				}
				units, err := data.NonnegativeInteger(fields[1], source.Quantity)
				if err != nil {
					return err
				}
				rows = append(rows, quantity{key: strings.Clone(fields[0]), units: units})
				return nil
			},
		})
	}
	if err := reader.ProjectAll(ctx, projections); err != nil {
		return nil, err
	}
	orders := *loaded[sources[0]]
	master := make(map[string]int64, len(orders))
	for _, row := range orders {
		if _, exists := master[row.key]; exists {
			return nil, fmt.Errorf("duplicate master key %q", row.key)
		}
		master[row.key] = row.units
	}
	shipped := make(map[string]int64)
	for _, source := range sources[1:] {
		for _, row := range *loaded[source] {
			if shipped[row.key] > math.MaxInt64-row.units {
				return nil, fmt.Errorf("shipment quantity overflow for %q", row.key)
			}
			shipped[row.key] += row.units
		}
	}
	keys := make([]string, 0, len(master)+len(shipped))
	for key := range master {
		keys = append(keys, key)
	}
	for key := range shipped {
		if _, known := master[key]; !known {
			keys = append(keys, key)
		}
	}
	slices.Sort(keys)
	output := make([][]any, 1, len(keys)+1)
	output[0] = compareHeader
	for _, key := range keys {
		ordered, known := master[key]
		actual := shipped[key]
		if ordered > maxExcelInteger || actual > maxExcelInteger {
			return nil, fmt.Errorf("%q quantities exceed the exact worksheet integer range", key)
		}
		balance := ordered - actual
		status := "partial"
		switch {
		case !known:
			status = "unknown_order"
		case balance == 0:
			status = "matched"
		case balance < 0:
			status = "over_shipped"
		case actual == 0:
			status = "missing"
		}
		output = append(output, []any{key, ordered, actual, balance, status})
	}
	return output, nil
}

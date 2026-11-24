package jobs

import (
	"context"
	"fmt"
	"math"
	"slices"
	"strings"

	"officerelay/internal/data"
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

// compare reuses identical projected inputs within one job. The ordering
// of the result follows the key and is independent of the source row order.
func compare(ctx context.Context, reader *data.Reader, directory string, spec Comparison) ([][]any, error) {
	loaded := make(map[Source][]quantity)
	read := func(source Source) ([]quantity, error) {
		if source.File == "" || source.Key == "" || source.Quantity == "" ||
			source.Key == source.Quantity {
			return nil, fmt.Errorf("each source needs a file and two distinct named columns")
		}
		source.File = relativeTo(directory, source.File)
		if rows, found := loaded[source]; found {
			return rows, nil
		}
		var rows []quantity
		err := reader.Project(ctx, source.File, source.Sheet, []string{source.Key, source.Quantity},
			func(_ int, fields []string) error {
				if strings.TrimSpace(fields[0]) == "" {
					return fmt.Errorf("empty key in %q", source.Key)
				}
				units, err := data.NonnegativeInteger(fields[1], source.Quantity)
				if err != nil {
					return err
				}
				rows = append(rows, quantity{key: strings.Clone(fields[0]), units: units})
				return nil
			})
		if err != nil {
			return nil, err
		}
		loaded[source] = rows
		return rows, nil
	}

	orders, err := read(spec.Master)
	if err != nil {
		return nil, err
	}
	master := make(map[string]int64, len(orders))
	for _, row := range orders {
		if _, exists := master[row.key]; exists {
			return nil, fmt.Errorf("duplicate master key %q", row.key)
		}
		master[row.key] = row.units
	}
	shipped := make(map[string]int64)
	for _, source := range spec.Shipments {
		rows, err := read(source)
		if err != nil {
			return nil, err
		}
		for _, row := range rows {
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

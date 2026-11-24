package jobs

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"math"
	"os"
	"path/filepath"
	"slices"
	"strconv"
	"strings"

	"officerelay/internal/data"
	"officerelay/internal/officecli"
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
	File     string `json:"file"`
	Sheet    string `json:"sheet,omitempty"`
	Key      string `json:"key_column"`
	Quantity string `json:"quantity_column"`
}

type Receipt struct {
	Output         string `json:"output"`
	Rows           int    `json:"rows"`
	OfficeCLICalls int    `json:"officecli_calls"`
}

func Run(ctx context.Context, jobPath, inputDirectory, outputPath string, client *officecli.Client) (Receipt, error) {
	var receipt Receipt
	spec, err := readComparison(jobPath)
	if err != nil {
		return receipt, err
	}
	if inputDirectory == "" {
		inputDirectory = filepath.Dir(jobPath)
	}
	if outputPath == "" {
		outputPath = relativeTo(filepath.Dir(jobPath), spec.Output)
	}
	rows, err := compare(ctx, inputDirectory, spec)
	if err != nil {
		return receipt, err
	}
	if err := writeWorkbook(ctx, client, outputPath, rows); err != nil {
		return receipt, err
	}
	return Receipt{Output: outputPath, Rows: len(rows) - 1, OfficeCLICalls: client.Calls}, nil
}

func readComparison(path string) (Comparison, error) {
	var spec Comparison
	file, err := os.Open(path)
	if err != nil {
		return spec, err
	}
	defer file.Close()
	decoder := json.NewDecoder(file)
	decoder.DisallowUnknownFields()
	if err := decoder.Decode(&spec); err != nil {
		return spec, fmt.Errorf("decode job: %w", err)
	}
	var extra any
	if err := decoder.Decode(&extra); !errors.Is(err, io.EOF) {
		return spec, fmt.Errorf("job must contain a single JSON object")
	}
	if spec.Version != 1 || spec.Kind != "compare_shipments" {
		return spec, fmt.Errorf("unsupported job kind %q or version %d", spec.Kind, spec.Version)
	}
	if len(spec.Shipments) == 0 {
		return spec, fmt.Errorf("job requires at least one shipment source")
	}
	return spec, nil
}

type quantity struct {
	key   string
	units int64
}

// compare reuses identical projected inputs within one job. The ordering
// of the result follows the key and is independent of the source row order.
func compare(ctx context.Context, directory string, spec Comparison) ([][]any, error) {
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
		err := data.Project(ctx, source.File, source.Sheet, []string{source.Key, source.Quantity},
			func(_ int, fields []string) error {
				if strings.TrimSpace(fields[0]) == "" {
					return fmt.Errorf("empty key in %q", source.Key)
				}
				units, err := strconv.ParseInt(strings.TrimSpace(fields[1]), 10, 64)
				if err != nil || units < 0 {
					return fmt.Errorf("%q must contain a nonnegative integer", source.Quantity)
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

func relativeTo(directory, path string) string {
	if filepath.IsAbs(path) {
		return filepath.Clean(path)
	}
	return filepath.Join(directory, path)
}

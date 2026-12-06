package recipes

import (
	"fmt"
	"slices"
	"strings"
	"unicode"

	"officeroutines/internal/data"
)

// RowParameter supplies a new key for every edit and SUM on one recorded row.
type RowParameter struct {
	Name      string `json:"name"`
	Table     string `json:"table"`
	KeyColumn string `json:"key_column"`
	Key       any    `json:"key"`
}

func (parameter RowParameter) KeyType() string { return rowKeyType(parameter.Key) }

func rowKeyType(value any) string {
	switch value.(type) {
	case string:
		return "text"
	case float64:
		return "number"
	case bool:
		return "boolean"
	default:
		return ""
	}
}

type rowAddress struct{ table, column, key string }

func addressOfRow(table, column string, key any) rowAddress {
	// Match the workbook table lookup's case folding. Key headers and values remain exact.
	table = strings.Map(func(r rune) rune {
		lowest := r
		for folded := unicode.SimpleFold(r); folded != r; folded = unicode.SimpleFold(folded) {
			lowest = min(lowest, folded)
		}
		return lowest
	}, table)
	return rowAddress{table: table, column: column, key: scalarKey(key)}
}

type rowParameterBinding struct {
	name       string
	key        any
	referenced bool
}

type rowParameterBindings struct {
	parameters map[rowAddress]*rowParameterBinding
	resolved   map[rowAddress]rowAddress
}

func bindRowParameters(specs []RowParameter, parameters map[string]any, used map[string]bool, resolve bool) (rowParameterBindings, error) {
	if len(specs) == 0 {
		return rowParameterBindings{}, nil
	}
	bindings := rowParameterBindings{
		parameters: make(map[rowAddress]*rowParameterBinding, len(specs)),
		resolved:   make(map[rowAddress]rowAddress),
	}
	kinds := make(map[string]string, len(specs))
	for _, spec := range specs {
		kind := spec.KeyType()
		if !namePattern.MatchString(spec.Name) || strings.TrimSpace(spec.Table) == "" || strings.TrimSpace(spec.KeyColumn) == "" ||
			kind == "" || !data.ValidExcelScalar(spec.Key) || spec.Key == "" {
			return rowParameterBindings{}, fmt.Errorf("a row parameter needs a name, table, key header, and nonblank scalar recorded key")
		}
		address := addressOfRow(spec.Table, spec.KeyColumn, spec.Key)
		if bindings.parameters[address] != nil {
			return rowParameterBindings{}, fmt.Errorf("a recorded row can have only one row parameter")
		}
		if previous := kinds[spec.Name]; previous != "" && previous != kind {
			return rowParameterBindings{}, fmt.Errorf("row parameter %q must use the same key type for every row it supplies", spec.Name)
		}
		kinds[spec.Name] = kind
		binding := &rowParameterBinding{name: spec.Name, key: spec.Key}
		if resolve {
			value, ok := parameters[spec.Name]
			if !ok {
				return rowParameterBindings{}, fmt.Errorf("missing recipe parameter %q", spec.Name)
			}
			if rowKeyType(value) != kind || !data.ValidExcelScalar(value) || value == "" {
				return rowParameterBindings{}, fmt.Errorf("row parameter %q needs a nonblank %s key", spec.Name, kind)
			}
			binding.key = value
			used[spec.Name] = true
		}
		bindings.parameters[address] = binding
	}
	return bindings, nil
}

func (bindings rowParameterBindings) bind(table, column string, recorded any) (any, error) {
	if len(bindings.parameters) == 0 {
		return recorded, nil
	}
	original := addressOfRow(table, column, recorded)
	key := recorded
	if binding := bindings.parameters[original]; binding != nil {
		binding.referenced = true
		key = binding.key
	}
	current := addressOfRow(table, column, key)
	if previous, ok := bindings.resolved[current]; ok && previous != original {
		return nil, fmt.Errorf("row parameters resolve different recorded rows in table %q to the same key", table)
	}
	bindings.resolved[current] = original
	return key, nil
}

func (bindings rowParameterBindings) bindSums(patch *data.LivePatch) error {
	if len(bindings.parameters) == 0 {
		return nil
	}
	sums := slices.Clone(patch.SumSpecs())
	for i, sum := range sums {
		if sum.RowSource == nil {
			continue
		}
		source := *sum.RowSource
		key, err := bindings.bind(source.Table, source.KeyColumn, source.Key)
		if err != nil {
			return err
		}
		source.Key = key
		sums[i].RowSource = &source
	}
	if patch.Sum != nil {
		patch.Sum = &sums[0]
	} else {
		patch.Sums = sums
	}
	return nil
}

func (bindings rowParameterBindings) checkReferences() error {
	for _, binding := range bindings.parameters {
		if !binding.referenced {
			return fmt.Errorf("row parameter %q does not point to a recorded edit or SUM row", binding.name)
		}
	}
	return nil
}

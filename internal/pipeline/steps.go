package pipeline

import (
	"bytes"
	"context"
	"encoding/json"
	"fmt"
	"slices"
	"strings"

	"officerelay/internal/data"
)

type stepHeader struct {
	Name string `json:"name"`
	Op   string `json:"op"`
}

type appendStep struct {
	stepHeader
	Inputs []string `json:"inputs"`
}

type joinStep struct {
	stepHeader
	Left        string `json:"left"`
	Right       string `json:"right"`
	Kind        string `json:"join_kind"`
	RightPrefix string `json:"right_prefix,omitempty"`
	Keys        []struct {
		Left  string `json:"left"`
		Right string `json:"right"`
	} `json:"keys"`
}

type filterStep struct {
	stepHeader
	Input string `json:"input"`
	Where []struct {
		Column string  `json:"column"`
		Test   string  `json:"test"`
		Value  *string `json:"value,omitempty"`
	} `json:"where"`
}

type dedupeStep struct {
	stepHeader
	Input string   `json:"input"`
	Keys  []string `json:"keys"`
	Keep  string   `json:"keep,omitempty"`
}

type groupStep struct {
	stepHeader
	Input  string   `json:"input"`
	By     []string `json:"by,omitempty"`
	Totals []struct {
		Name   string `json:"name"`
		Op     string `json:"op"`
		Column string `json:"column,omitempty"`
	} `json:"totals"`
}

func (run *engine) step(ctx context.Context, raw json.RawMessage) error {
	var header stepHeader
	if err := json.Unmarshal(raw, &header); err != nil {
		return fmt.Errorf("decode pipeline step: %w", err)
	}
	if err := run.available(header.Name); err != nil {
		return err
	}
	decoder := json.NewDecoder(bytes.NewReader(raw))
	decoder.DisallowUnknownFields()
	var result relation
	var err error
	switch header.Op {
	case "append":
		var spec appendStep
		if err = decoder.Decode(&spec); err == nil {
			result, err = run.append(ctx, spec)
		}
	case "join":
		var spec joinStep
		if err = decoder.Decode(&spec); err == nil {
			result, err = run.join(ctx, spec)
		}
	case "filter":
		var spec filterStep
		if err = decoder.Decode(&spec); err == nil {
			result, err = run.filter(ctx, spec)
		}
	case "deduplicate":
		var spec dedupeStep
		if err = decoder.Decode(&spec); err == nil {
			result, err = run.deduplicate(ctx, spec)
		}
	case "group":
		var spec groupStep
		if err = decoder.Decode(&spec); err == nil {
			result, err = run.group(ctx, spec)
		}
	default:
		err = fmt.Errorf("unknown operation %q", header.Op)
	}
	if err != nil {
		return fmt.Errorf("step %q: %w", header.Name, err)
	}
	run.named[header.Name] = result
	return nil
}

func (run *engine) append(ctx context.Context, spec appendStep) (relation, error) {
	if len(spec.Inputs) == 0 {
		return relation{}, fmt.Errorf("append requires input tables")
	}
	inputs := make([]relation, 0, len(spec.Inputs))
	for _, name := range spec.Inputs {
		input, err := run.table(name)
		if err != nil {
			return relation{}, err
		}
		inputs = append(inputs, input)
	}
	return run.appendTables(ctx, inputs)
}

func (run *engine) join(ctx context.Context, spec joinStep) (relation, error) {
	left, err := run.table(spec.Left)
	if err != nil {
		return relation{}, err
	}
	right, err := run.table(spec.Right)
	if err != nil {
		return relation{}, err
	}
	if len(spec.Keys) == 0 {
		return relation{}, fmt.Errorf("join requires at least one key pair")
	}
	on := make([]string, 0, len(spec.Keys))
	for _, pair := range spec.Keys {
		l, err := left.column(pair.Left)
		if err != nil {
			return relation{}, err
		}
		r, err := right.column(pair.Right)
		if err != nil {
			return relation{}, err
		}
		if left.columns[l].Type != right.columns[r].Type || left.columns[l].Scale != right.columns[r].Scale {
			return relation{}, fmt.Errorf("join keys %q and %q have different types", pair.Left, pair.Right)
		}
		on = append(on, columnRef("l.", l)+" = "+columnRef("r.", r))
	}
	columns := slices.Clone(left.columns)
	refs := left.refs("l.")
	var joinType, where string
	switch spec.Kind {
	case "inner":
		joinType = "INNER"
	case "left":
		joinType = "LEFT"
	case "full":
		joinType = "FULL OUTER"
		for i := range columns {
			columns[i].Nullable = true
		}
	case "left_only":
		joinType, where = "LEFT", " WHERE r._ord IS NULL"
	case "right_only":
		joinType, where = "RIGHT", " WHERE l._ord IS NULL"
		columns, refs = right.columns, right.refs("r.")
	default:
		return relation{}, fmt.Errorf("unknown join kind %q", spec.Kind)
	}
	if spec.Kind != "left_only" && spec.Kind != "right_only" {
		prefix := spec.RightPrefix
		if prefix == "" {
			prefix = "right_"
		}
		for _, column := range right.columns {
			column.Name = prefix + column.Name
			column.Nullable = column.Nullable || spec.Kind != "inner"
			columns = append(columns, column)
		}
		refs = append(refs, right.refs("r.")...)
	}
	query := "SELECT " + strings.Join(refs, ",") + " FROM " + left.id + " l " +
		joinType + " JOIN " + right.id + " r ON " + strings.Join(on, " AND ") + where +
		" ORDER BY l._ord IS NULL, l._ord, r._ord"
	return run.materialize(ctx, columns, query)
}

func (run *engine) filter(ctx context.Context, spec filterStep) (relation, error) {
	input, err := run.table(spec.Input)
	if err != nil {
		return relation{}, err
	}
	if len(spec.Where) == 0 {
		return relation{}, fmt.Errorf("filter requires conditions")
	}
	tests := map[string]string{"eq": "=", "ne": "<>", "lt": "<", "le": "<=", "gt": ">", "ge": ">="}
	var conditions []string
	var args []any
	for _, test := range spec.Where {
		index, err := input.column(test.Column)
		if err != nil {
			return relation{}, err
		}
		ref := columnRef("", index)
		switch test.Test {
		case "is_null", "not_null":
			if test.Value != nil {
				return relation{}, fmt.Errorf("null filter takes no value")
			}
			if test.Test == "is_null" {
				conditions = append(conditions, ref+" IS NULL")
			} else {
				conditions = append(conditions, ref+" IS NOT NULL")
			}
		default:
			operator, valid := tests[test.Test]
			if !valid || test.Value == nil {
				return relation{}, fmt.Errorf("filter test %q expects a valid comparison and a value", test.Test)
			}
			column := input.columns[index]
			column.Nullable = false
			value, err := column.parse(*test.Value, data.Format{})
			if err != nil {
				return relation{}, err
			}
			conditions = append(conditions, ref+" "+operator+" ?")
			args = append(args, value)
		}
	}
	query := "SELECT " + strings.Join(input.refs(""), ",") + " FROM " + input.id +
		" WHERE " + strings.Join(conditions, " AND ") + " ORDER BY _ord"
	return run.materialize(ctx, input.columns, query, args...)
}

func (run *engine) deduplicate(ctx context.Context, spec dedupeStep) (relation, error) {
	input, err := run.table(spec.Input)
	if err != nil {
		return relation{}, err
	}
	keys, err := input.keys(spec.Keys, "")
	if err != nil {
		return relation{}, err
	}
	if len(keys) == 0 {
		return relation{}, fmt.Errorf("deduplicate requires key columns")
	}
	var order string
	switch spec.Keep {
	case "", "first":
		order = "ASC"
	case "last":
		order = "DESC"
	default:
		return relation{}, fmt.Errorf("unknown deduplication choice %q", spec.Keep)
	}
	columns := strings.Join(input.refs(""), ",")
	query := "SELECT " + columns + " FROM (SELECT " + columns +
		", _ord, ROW_NUMBER() OVER (PARTITION BY " + strings.Join(keys, ",") +
		" ORDER BY _ord " + order + ") AS _number FROM " + input.id +
		") WHERE _number = 1 ORDER BY _ord"
	return run.materialize(ctx, input.columns, query)
}

func (run *engine) group(ctx context.Context, spec groupStep) (relation, error) {
	input, err := run.table(spec.Input)
	if err != nil {
		return relation{}, err
	}
	if len(spec.Totals) == 0 {
		return relation{}, fmt.Errorf("group requires totals")
	}
	keys, err := input.keys(spec.By, "")
	if err != nil {
		return relation{}, err
	}
	var columns []Column
	for _, key := range spec.By {
		index, _ := input.column(key)
		columns = append(columns, input.columns[index])
	}
	selects := slices.Clone(keys)
	for _, total := range spec.Totals {
		col := Column{Name: total.Name, Type: "integer"}
		switch total.Op {
		case "count":
			if total.Column != "" {
				return relation{}, fmt.Errorf("count totals count rows and take no column")
			}
			selects = append(selects, "COUNT(*)")
		case "sum":
			index, err := input.column(total.Column)
			if err != nil {
				return relation{}, err
			}
			source := input.columns[index]
			if source.Type != "integer" && source.Type != "decimal" {
				return relation{}, fmt.Errorf("sum requires an integer or decimal column")
			}
			col.Type, col.Scale = source.Type, source.Scale
			selects = append(selects, "COALESCE(SUM("+columnRef("", index)+"),0)")
		default:
			return relation{}, fmt.Errorf("unknown total operation %q", total.Op)
		}
		columns = append(columns, col)
	}
	query := "SELECT " + strings.Join(selects, ",") + " FROM " + input.id
	if len(keys) > 0 {
		query += " GROUP BY " + strings.Join(keys, ",") + " ORDER BY MIN(_ord)"
	}
	return run.materialize(ctx, columns, query)
}

func (run *engine) materialize(ctx context.Context, columns []Column, query string, args ...any) (relation, error) {
	if err := checkColumns(columns); err != nil {
		return relation{}, err
	}
	table, err := run.newTable(ctx, columns)
	if err != nil {
		return relation{}, err
	}
	return table, run.store.exec(ctx, table.insert()+" "+query, args...)
}

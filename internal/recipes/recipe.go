package recipes

import (
	"encoding/json"
	"fmt"
	"math"
	"regexp"
	"slices"
	"strings"
	"unicode/utf16"

	"officeroutines/internal/data"
	"officeroutines/internal/ooxml"
)

const Version = 1

var namePattern = regexp.MustCompile(`^[A-Za-z0-9][A-Za-z0-9_-]{0,63}$`)

// A recipe edits named targets in one Office app. Earlier Excel recipes
// omit app and use a named table with typed scalar keys and values.
type Recipe struct {
	Version     int          `json:"version"`
	App         ooxml.App    `json:"app,omitempty"`
	Description string       `json:"description,omitempty"`
	Table       string       `json:"table,omitempty"`
	Key         string       `json:"key,omitempty"`
	DateSystem  int          `json:"date_system,omitempty"`
	Changes     []Change     `json:"changes,omitempty"`
	TextChanges []TextChange `json:"text_changes,omitempty"`
}

type Change struct {
	Row       json.RawMessage `json:"row"`
	Column    string          `json:"column"`
	Value     json.RawMessage `json:"value,omitempty"`
	Parameter string          `json:"parameter,omitempty"`
}

func (r Recipe) Validate() error {
	if r.Host() != ooxml.Excel {
		_, err := r.bindText(nil, false)
		return err
	}
	_, err := r.bind(nil, false)
	return err
}

func (r Recipe) Host() ooxml.App {
	if r.App == "" {
		return ooxml.Excel
	}
	return r.App
}

// Bind resolves the same keyed cell edits for both replay backends. The
// mask keeps unstated cells out of a sparse update, including blank values.
func (r Recipe) Bind(parameters map[string]any) (data.LivePatch, error) {
	return r.bind(parameters, true)
}

func (r Recipe) bind(parameters map[string]any, resolve bool) (data.LivePatch, error) {
	if r.Host() != ooxml.Excel || len(r.TextChanges) != 0 {
		return data.LivePatch{}, fmt.Errorf("choose an Excel table recipe for this operation")
	}
	if r.Version != Version || strings.TrimSpace(r.Table) == "" || strings.TrimSpace(r.Key) == "" || len(r.Changes) == 0 {
		return data.LivePatch{}, fmt.Errorf("a version %d recipe needs a named table, a key header, and cell changes", Version)
	}
	if len(r.Changes) > data.MaxLivePatchCells {
		return data.LivePatch{}, fmt.Errorf("the recipe exceeds the %d-cell limit", data.MaxLivePatchCells)
	}
	if r.DateSystem != 0 && r.DateSystem != 1900 && r.DateSystem != 1904 {
		return data.LivePatch{}, fmt.Errorf("recipe date_system must be 1900 or 1904")
	}
	patch := data.LivePatch{Table: r.Table, Keys: []string{r.Key}, Headers: []string{r.Key}, RecipeDateSystem: &r.DateSystem}
	rows := make(map[string]int)
	columns := make(map[string]int)
	used := make(map[string]bool)
	type edit struct {
		row, column int
		value       any
	}
	edits := make([]edit, 0, len(r.Changes))
	for _, change := range r.Changes {
		if strings.TrimSpace(change.Column) == "" || change.Column == r.Key {
			return data.LivePatch{}, fmt.Errorf("recipe changes require a non-key column header")
		}
		key, err := decodeScalar(change.Row)
		if err != nil || key == nil || key == "" {
			return data.LivePatch{}, fmt.Errorf("recipe changes require a nonblank scalar row key")
		}
		keyID := scalarKey(key)
		row, found := rows[keyID]
		if !found {
			row = len(rows)
			rows[keyID] = row
			patch.Rows = append(patch.Rows, []any{key})
		}
		column := columns[change.Column]
		if column == 0 {
			column = len(patch.Headers)
			columns[change.Column] = column
			patch.Headers = append(patch.Headers, change.Column)
		}
		value, err := change.resolveValue(parameters, used, resolve)
		if err != nil {
			return data.LivePatch{}, err
		}
		edits = append(edits, edit{row: row, column: column, value: value})
	}
	if len(patch.Rows)*len(patch.Headers) > data.MaxLivePatchCells {
		return data.LivePatch{}, fmt.Errorf("the recipe exceeds the %d-cell replay window", data.MaxLivePatchCells)
	}
	if resolve && len(used) != len(parameters) {
		return data.LivePatch{}, fmt.Errorf("the recipe received unexpected parameters")
	}
	for i := range patch.Rows {
		patch.Rows[i] = slices.Grow(patch.Rows[i], len(patch.Headers)-1)[:len(patch.Headers)]
		patch.Mask = append(patch.Mask, make([]bool, len(patch.Headers)))
	}
	for _, change := range edits {
		if patch.Mask[change.row][change.column] {
			return data.LivePatch{}, fmt.Errorf("the recipe changes the same cell twice")
		}
		patch.Rows[change.row][change.column] = change.value
		patch.Mask[change.row][change.column] = true
	}
	return patch, nil
}

func (c Change) resolveValue(parameters map[string]any, used map[string]bool, resolve bool) (any, error) {
	if c.Parameter == "" {
		return decodeScalar(c.Value)
	}
	if !namePattern.MatchString(c.Parameter) || len(c.Value) != 0 {
		return nil, fmt.Errorf("a parameterized change needs a valid parameter name")
	}
	if !resolve {
		return nil, nil
	}
	value, ok := parameters[c.Parameter]
	if !ok {
		return nil, fmt.Errorf("missing recipe parameter %q", c.Parameter)
	}
	if !validScalar(value) {
		return nil, fmt.Errorf("invalid value for recipe parameter %q", c.Parameter)
	}
	used[c.Parameter] = true
	return value, nil
}

func decodeScalar(encoded json.RawMessage) (any, error) {
	var value any
	if err := json.Unmarshal(encoded, &value); err != nil || !validScalar(value) {
		return nil, fmt.Errorf("recipe values must be Excel text, numbers, booleans, or null")
	}
	return value, nil
}

func validScalar(value any) bool {
	switch v := value.(type) {
	case string:
		length := 0
		for _, r := range v {
			length += utf16.RuneLen(r)
		}
		return length <= 32767
	case float64:
		return !math.IsNaN(v) && !math.IsInf(v, 0)
	case bool, nil:
		return true
	default:
		return false
	}
}

func scalarKey(value any) string {
	if number, ok := value.(float64); ok && number == 0 {
		value = float64(0)
	}
	key, _ := json.Marshal(value)
	return string(key)
}

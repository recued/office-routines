package recipes

import (
	"context"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"

	"officeroutines/internal/data"
	"officeroutines/internal/officecli"
	"officeroutines/internal/ooxml"
	"officeroutines/internal/publish"
	"officeroutines/internal/staging"
)

const recipeScratchBytes = 64 << 20

type cellEdit struct {
	address string
	want    any
	actual  any
	style   int
}

type savedPlan struct {
	table      ooxml.ExcelTable
	columns    []int
	rows       int
	cells      []cellEdit
	dateSystem int
}

func applySaved(ctx context.Context, options Options, patch data.LivePatch, receipt Receipt) (Receipt, error) {
	files, err := savedPaths(options.Files, ".xlsx")
	if err != nil {
		return receipt, err
	}
	if options.InPlace {
		if len(files) != 1 || options.Output != "" {
			return receipt, fmt.Errorf("in-place replay needs one saved XLSX and no output directory")
		}
		if !options.Preview {
			return applyInPlace(ctx, files[0], patch, receipt)
		}
	}
	var stage, destination string
	if !options.Preview {
		if options.Output == "" {
			return receipt, fmt.Errorf("choose a new output directory for verified workbook copies")
		}
		destination, err = filepath.Abs(options.Output)
		if err != nil {
			return receipt, err
		}
		if _, err := os.Lstat(destination); !errors.Is(err, os.ErrNotExist) {
			if err != nil {
				return receipt, err
			}
			return receipt, fmt.Errorf("output directory already exists")
		}
		stage, err = os.MkdirTemp(filepath.Dir(destination), ".ofrt-replay-")
		if err != nil {
			return receipt, err
		}
		defer os.RemoveAll(stage)
	}
	usedNames := make(map[string]bool)
	client := officecli.Client{}
	for _, file := range files {
		out := TargetResult{Workbook: file}
		working := file
		if !options.Preview {
			name := copyName(filepath.Base(file), usedNames)
			working = filepath.Join(stage, name)
			if err := data.CopySaved(ctx, file, working); err != nil {
				return receipt, err
			}
			out.Output = filepath.Join(destination, name)
		}
		plan, err := prepareSaved(ctx, working, patch)
		if err != nil {
			return receipt, fmt.Errorf("%s: %w", file, err)
		}
		if !options.Preview {
			if err := writeSaved(ctx, &client, working, patch, plan); err != nil {
				return receipt, fmt.Errorf("%s: %w", file, err)
			}
		}
		out.Rows, out.Cells = plan.rows, len(plan.cells)
		receipt.Targets = append(receipt.Targets, out)
	}
	if !options.Preview {
		if err := ctx.Err(); err != nil {
			return receipt, err
		}
		if err := publish.MoveNew(stage, destination); err != nil {
			return receipt, fmt.Errorf("publish verified recipe results: %w", err)
		}
	}
	receipt.OfficeCLICalls = client.Calls
	return receipt, nil
}

func savedPaths(files []string, extension string) ([]string, error) {
	if len(files) == 0 {
		return nil, fmt.Errorf("choose at least one saved %s file", extension)
	}
	paths := make([]string, 0, len(files))
	seen := make(map[string]bool)
	for _, name := range files {
		if !strings.EqualFold(filepath.Ext(name), extension) {
			return nil, fmt.Errorf("saved recipe targets must be %s files", extension)
		}
		path, err := filepath.Abs(name)
		if err != nil {
			return nil, err
		}
		path, err = filepath.EvalSymlinks(path)
		if err != nil {
			return nil, err
		}
		info, err := os.Stat(path)
		if err != nil || !info.Mode().IsRegular() {
			return nil, fmt.Errorf("%s must be a readable regular %s file", path, extension)
		}
		if seen[path] {
			return nil, fmt.Errorf("%s is selected more than once", path)
		}
		seen[path] = true
		paths = append(paths, path)
	}
	return paths, nil
}

func copyName(base string, used map[string]bool) string {
	name := base
	extension := filepath.Ext(base)
	for index := 2; used[strings.ToLower(name)]; index++ {
		name = fmt.Sprintf("%s-%d%s", strings.TrimSuffix(base, extension), index, extension)
	}
	used[strings.ToLower(name)] = true
	return name
}

func prepareSaved(ctx context.Context, file string, patch data.LivePatch) (plan savedPlan, err error) {
	source, err := os.Open(file)
	if err != nil {
		return plan, err
	}
	defer source.Close()
	info, err := source.Stat()
	if err != nil {
		return plan, err
	}
	area, err := staging.New("", recipeScratchBytes)
	if err != nil {
		return plan, err
	}
	defer func() { err = errors.Join(err, area.Close()) }()
	workbook, err := ooxml.OpenWorkbook(source, info.Size())
	if err != nil {
		return plan, err
	}
	defer func() { err = errors.Join(err, workbook.Close()) }()
	plan.dateSystem = 1900
	if workbook.Date1904 {
		plan.dateSystem = 1904
	}
	if err := checkSavedDateSystem(patch, plan.dateSystem); err != nil {
		return plan, err
	}
	plan.table, err = workbook.Table("", patch.Table)
	if err != nil {
		return plan, err
	}
	keys := make(map[string]int, len(patch.Rows))
	for index, row := range patch.Rows {
		keys[scalarKey(row[0])] = index
	}
	matched := make([]bool, len(patch.Rows))
	plan.columns, err = workbook.TableCells(ctx, plan.table, patch.Headers, area, func(number int, columns []int, fields []ooxml.ExcelCell) error {
		value, err := savedScalar(fields[0])
		if err != nil {
			return fmt.Errorf("key in row %d: %w", number, err)
		}
		row, found := keys[scalarKey(value)]
		if !found {
			return nil
		}
		if err := checkLegacyDateCell(workbook, patch, value, fields[0]); err != nil {
			return fmt.Errorf("key in row %d: %w", number, err)
		}
		if matched[row] {
			return fmt.Errorf("the saved target contains a duplicate recipe key in row %d", number)
		}
		matched[row] = true
		plan.rows++
		for index, edit := range patch.Mask[row] {
			if !edit {
				continue
			}
			address, err := excelize.CoordinatesToCellName(columns[index], number)
			if err != nil {
				return err
			}
			value, err := savedScalar(fields[index])
			if err != nil {
				return fmt.Errorf("cell %s: %w", address, err)
			}
			if err := checkLegacyDateCell(workbook, patch, patch.Rows[row][index], fields[index]); err != nil {
				return fmt.Errorf("cell %s: %w", address, err)
			}
			plan.cells = append(plan.cells, cellEdit{address: address, want: patch.Rows[row][index], actual: value, style: fields[index].Style})
		}
		return nil
	})
	if err == nil && plan.rows != len(patch.Rows) {
		err = fmt.Errorf("the saved target is missing %d recipe keys", len(patch.Rows)-plan.rows)
	}
	return plan, err
}

func checkSavedDateSystem(patch data.LivePatch, target int) error {
	if patch.RecipeDateSystem == nil || *patch.RecipeDateSystem == 0 || *patch.RecipeDateSystem == target {
		return nil
	}
	for _, row := range patch.Rows {
		for _, value := range row {
			if _, number := value.(float64); number {
				return fmt.Errorf("numeric recipe values require the source date system %d, and the target uses %d", *patch.RecipeDateSystem, target)
			}
		}
	}
	return nil
}

func checkLegacyDateCell(book *ooxml.Workbook, patch data.LivePatch, value any, cell ooxml.ExcelCell) error {
	if _, number := value.(float64); !number || patch.RecipeDateSystem == nil || *patch.RecipeDateSystem != 0 {
		return nil
	}
	date, err := book.IsDateStyle(cell.Style)
	if err != nil {
		return err
	}
	if date {
		return fmt.Errorf("record the recipe again or confirm and set its date_system before replaying numeric dates")
	}
	return nil
}

func savedScalar(cell ooxml.ExcelCell) (any, error) {
	if cell.Formula != nil || cell.ValueMetadata != 0 {
		return nil, fmt.Errorf("recipe edits use plain values and cannot replace formulas or rich data")
	}
	if cell.Value == "" {
		return nil, nil
	}
	switch cell.Type {
	case "s", "inlineStr", "str":
		return cell.Value, nil
	case "", "n":
		if number, err := strconv.ParseFloat(cell.Value, 64); err == nil && validScalar(number) {
			return number, nil
		}
	case "b":
		if cell.Value == "1" || cell.Value == "0" {
			return cell.Value == "1", nil
		}
	}
	return nil, fmt.Errorf("unsupported saved Excel cell type %q", cell.Type)
}

func writeSaved(ctx context.Context, client *officecli.Client, file string, patch data.LivePatch, before savedPlan) error {
	edits := make([]officecli.Edit, 0, len(before.cells))
	for _, cell := range before.cells {
		var props map[string]any
		switch cell.want.(type) {
		case nil:
			props = map[string]any{"clear": true}
		case float64:
			props = map[string]any{"value": cell.want, "type": "number"}
		case bool:
			props = map[string]any{"value": cell.want, "type": "boolean"}
		case string:
			props = map[string]any{"value": cell.want, "type": "string"}
		}
		edits = append(edits, officecli.Edit{Command: "set", Path: "/" + before.table.Sheet + "/" + cell.address, Props: props})
	}
	if err := client.Batch(ctx, file, edits); err != nil {
		return err
	}
	after, err := prepareSaved(ctx, file, patch)
	if err != nil {
		return fmt.Errorf("verify saved recipe: %w", err)
	}
	if before.table != after.table || before.dateSystem != after.dateSystem || !slices.Equal(before.columns, after.columns) || len(before.cells) != len(after.cells) {
		return fmt.Errorf("the target table layout changed during recipe replay")
	}
	for index, cell := range after.cells {
		want := before.cells[index]
		if cell.address != want.address || cell.actual != want.want || cell.style != want.style {
			return fmt.Errorf("readback differed in value, type, or style at %s", want.address)
		}
	}
	return nil
}

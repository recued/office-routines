package recipes

import (
	"context"
	"fmt"
	"os"
	"path/filepath"
	"strings"

	"officeroutines/internal/data"
	"officeroutines/internal/ooxml"
	"officeroutines/internal/publish"
)

type TextChange struct {
	Target    string `json:"target"`
	Value     string `json:"value,omitempty"`
	Parameter string `json:"parameter,omitempty"`
}

type LiveTextBackend interface {
	EditText(context.Context, string, ooxml.App, []ooxml.TextEdit, bool) ([]ooxml.TextChange, error)
}

func (recipe Recipe) bindText(parameters map[string]any, resolve bool) ([]ooxml.TextEdit, error) {
	app := recipe.Host()
	if recipe.Version != Version || (app != ooxml.WordApp && app != ooxml.SlidesApp) ||
		recipe.Table != "" || recipe.Key != "" || recipe.DateSystem != 0 || len(recipe.Changes) != 0 ||
		len(recipe.RowParameters) != 0 ||
		recipe.FinalSelection != nil || recipe.Sum != nil || len(recipe.Sums) != 0 ||
		len(recipe.TextChanges) == 0 || len(recipe.TextChanges) > ooxml.MaxTextTargets {
		return nil, fmt.Errorf("a Word or PowerPoint recipe needs only named text changes for its app")
	}
	used := make(map[string]bool)
	targets := make(map[string]bool)
	edits := make([]ooxml.TextEdit, 0, len(recipe.TextChanges))
	for _, change := range recipe.TextChanges {
		if strings.TrimSpace(change.Target) == "" || targets[change.Target] || !ooxml.ValidOfficeText(change.Target) {
			return nil, fmt.Errorf("every recipe text target needs a unique name")
		}
		targets[change.Target] = true
		value := change.Value
		if change.Parameter != "" {
			if !namePattern.MatchString(change.Parameter) || value != "" {
				return nil, fmt.Errorf("a parameterized text change needs a valid parameter name")
			}
			if resolve {
				var ok bool
				if value, ok = parameters[change.Parameter].(string); !ok {
					return nil, fmt.Errorf("enter text for parameter %q", change.Parameter)
				}
				used[change.Parameter] = true
			}
		}
		if !ooxml.ValidOfficeText(value) {
			return nil, fmt.Errorf("text target %q needs a single-line value up to 4,096 bytes", change.Target)
		}
		edits = append(edits, ooxml.TextEdit{Target: change.Target, Value: value})
	}
	if resolve && len(used) != len(parameters) {
		return nil, fmt.Errorf("the recipe received unexpected parameters")
	}
	return edits, nil
}

func applyTextRecipe(ctx context.Context, recipe Recipe, options Options, live LiveBackend, receipt Receipt) (Receipt, error) {
	edits, err := recipe.bindText(options.Parameters, true)
	if err != nil {
		return receipt, err
	}
	if options.Workbook != "" || options.InPlace {
		return receipt, fmt.Errorf("choose a live document or save verified copies for this recipe")
	}
	if options.Document == "" {
		return applySavedText(ctx, recipe.Host(), options, edits, receipt)
	}
	if len(options.Files) != 0 || options.Output != "" {
		return receipt, fmt.Errorf("choose one live document or saved files")
	}
	backend, ok := live.(LiveTextBackend)
	if !ok {
		return receipt, fmt.Errorf("connect the document to replay this recipe")
	}
	changes, err := backend.EditText(ctx, options.Document, recipe.Host(), edits, options.Preview)
	if err != nil {
		return receipt, err
	}
	receipt.Targets = []TargetResult{{Workbook: options.Document, Cells: len(changes), Text: changes}}
	return receipt, nil
}

func applySavedText(ctx context.Context, app ooxml.App, options Options, edits []ooxml.TextEdit, receipt Receipt) (Receipt, error) {
	files, err := savedPaths(options.Files, app.Extension())
	if err != nil {
		return receipt, err
	}
	var stage, destination string
	if !options.Preview {
		if options.Output == "" {
			return receipt, fmt.Errorf("choose a new directory for verified %s copies", app)
		}
		destination, err = filepath.Abs(options.Output)
		if err != nil {
			return receipt, err
		}
		if _, err := os.Lstat(destination); !os.IsNotExist(err) {
			return receipt, fmt.Errorf("choose a new results directory: %s", destination)
		}
		stage, err = os.MkdirTemp(filepath.Dir(destination), ".ofrt-text-")
		if err != nil {
			return receipt, err
		}
		defer os.RemoveAll(stage)
	}
	names := make(map[string]bool)
	for _, file := range files {
		target := TargetResult{Workbook: file}
		source := file
		output := ""
		if !options.Preview {
			name := copyName(filepath.Base(file), names)
			output = filepath.Join(stage, name)
			target.Output = filepath.Join(destination, name)
			input, err := os.MkdirTemp(stage, ".input-")
			if err != nil {
				return Receipt{}, err
			}
			source = filepath.Join(input, "source"+app.Extension())
			if err := data.CopySaved(ctx, file, source); err != nil {
				return Receipt{}, err
			}
		}
		changes, err := replayNamedText(ctx, source, output, app, edits)
		if err != nil {
			return Receipt{}, fmt.Errorf("%s: %w", file, err)
		}
		if output != "" {
			if err := os.Remove(source); err != nil {
				return Receipt{}, err
			}
			if err := os.Remove(filepath.Dir(source)); err != nil {
				return Receipt{}, err
			}
		}
		target.Cells, target.Text = len(changes), changes
		receipt.Targets = append(receipt.Targets, target)
	}
	if !options.Preview {
		if err := ctx.Err(); err != nil {
			return Receipt{}, err
		}
		if err := publish.MoveNew(stage, destination); err != nil {
			return Receipt{}, fmt.Errorf("publish verified document copies: %w", err)
		}
	}
	return receipt, nil
}

func replayNamedText(ctx context.Context, source, output string, app ooxml.App, edits []ooxml.TextEdit) ([]ooxml.TextChange, error) {
	text, err := ooxml.OpenNamedText(ctx, source, app)
	if err != nil {
		return nil, err
	}
	defer text.Close()
	changes, err := text.Preview(edits)
	if err != nil || output == "" {
		return changes, err
	}
	if err := text.Write(ctx, output, edits); err != nil {
		return nil, err
	}
	return changes, ooxml.VerifyNamedText(ctx, output, app, edits)
}

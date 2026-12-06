package recipes

import (
	"context"
	"encoding/json"
	"fmt"

	"officeroutines/internal/data"
	"officeroutines/internal/ooxml"
)

type Options struct {
	Name        string         `json:"name" jsonschema:"Name of the recipe saved in the local library"`
	Files       []string       `json:"files,omitempty" jsonschema:"Saved files in the recipe's Office format"`
	Output      string         `json:"output,omitempty" jsonschema:"New directory for verified Office copies"`
	Workbook    string         `json:"workbook,omitempty" jsonschema:"Full path or alias of one connected Excel workbook"`
	Document    string         `json:"document,omitempty" jsonschema:"Full path or alias of one connected Word document or PowerPoint deck"`
	Preview     bool           `json:"preview,omitempty" jsonschema:"Check target rows without modifying the workbooks"`
	PreviewID   string         `json:"preview_id,omitempty" jsonschema:"Apply an Excel preview only while its recipe, inputs, and target state still match"`
	InPlace     bool           `json:"in_place,omitempty" jsonschema:"Replace the one selected saved XLSX after readback"`
	Parameters  map[string]any `json:"parameters,omitempty" jsonschema:"Typed values for the recipe's named parameters"`
	ExpectedApp ooxml.App      `json:"-"`
}

type Receipt struct {
	Recipe         string         `json:"recipe"`
	RunID          string         `json:"run_id,omitempty"`
	Preview        bool           `json:"preview"`
	PreviewID      string         `json:"preview_id,omitempty"`
	Targets        []TargetResult `json:"targets"`
	OfficeCLICalls int            `json:"officecli_calls"`
}

type TargetResult struct {
	Workbook    string                 `json:"workbook"`
	Output      string                 `json:"output,omitempty"`
	Rows        int                    `json:"rows"`
	Cells       int                    `json:"cells"`
	Text        []ooxml.TextChange     `json:"text,omitempty"`
	Selection   string                 `json:"selection,omitempty"`
	Sum         *data.ExcelSumResult   `json:"sum,omitempty"`
	Sums        []data.ExcelSumResult  `json:"sums,omitempty"`
	EditPreview *data.ExcelEditPreview `json:"edit_preview,omitempty"`
}

type LiveBackend interface {
	Version(context.Context, string) (data.LiveVersion, error)
	Patch(context.Context, data.LivePatch) (data.LiveWrite, error)
}

func (library Library) Apply(ctx context.Context, options Options, live LiveBackend) (Receipt, error) {
	recipe, err := library.Load(options.Name)
	if err != nil {
		return Receipt{Recipe: options.Name, Preview: options.Preview}, err
	}
	return recipe.Apply(ctx, options, live)
}

func (recipe Recipe) Apply(ctx context.Context, options Options, live LiveBackend) (Receipt, error) {
	receipt := Receipt{Recipe: options.Name, Preview: options.Preview}
	if options.PreviewID != "" && (options.Preview || !data.ValidPreviewID(options.PreviewID)) {
		return receipt, fmt.Errorf("supply a valid preview ID when applying an Excel recipe")
	}
	if options.ExpectedApp != "" && recipe.Host() != options.ExpectedApp {
		return receipt, fmt.Errorf("this recipe belongs to %s", recipe.Host())
	}
	if recipe.Host() != ooxml.Excel {
		if options.PreviewID != "" {
			return receipt, fmt.Errorf("applying a specific preview requires an Excel recipe")
		}
		return applyTextRecipe(ctx, recipe, options, live, receipt)
	}
	if options.Document != "" {
		return receipt, fmt.Errorf("an Excel recipe needs an Excel workbook")
	}
	if recipe.RequiresLiveExcel() && options.Workbook == "" {
		return receipt, fmt.Errorf("this recipe requires live Excel. Choose an open, connected workbook")
	}
	patch, err := recipe.Bind(options.Parameters)
	if err != nil {
		return receipt, err
	}
	patch.Preview = options.Preview
	if options.Preview || options.PreviewID != "" {
		patch.PreviewRecipe, err = previewRecipeKey(options, recipe)
		if err != nil {
			return receipt, err
		}
		patch.PreviewID = options.PreviewID
	}
	if options.Workbook == "" {
		return applySaved(ctx, options, patch, receipt)
	}
	if len(options.Files) != 0 || options.Output != "" || options.InPlace {
		return receipt, fmt.Errorf("choose either one live workbook or saved workbook files")
	}
	if live == nil {
		return receipt, fmt.Errorf("live recipe replay requires a companion connection")
	}
	patch.Workbook = options.Workbook
	patch.Version, err = live.Version(ctx, patch.Workbook)
	if err != nil {
		return receipt, err
	}
	if encoded, err := json.Marshal(patch); err != nil || len(encoded) > data.MaxLivePatchBytes {
		return receipt, fmt.Errorf("resolved recipe exceeds the live patch size limit")
	}
	result, err := live.Patch(ctx, patch)
	if err != nil {
		return receipt, err
	}
	receipt.Targets = []TargetResult{{
		Workbook: options.Workbook, Rows: result.Rows, Cells: result.Cells,
		Selection: result.Selection, Sum: result.Sum, Sums: result.Sums,
	}}
	if options.Preview {
		receipt.Targets[0].EditPreview = result.EditPreview
	}
	receipt.PreviewID = result.PreviewID
	return receipt, nil
}

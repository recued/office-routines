package recipes

import (
	"context"
	"fmt"
	"runtime"

	"officeroutines/internal/data"
	"officeroutines/internal/officecli"
	"officeroutines/internal/staging"
)

func applyInPlace(ctx context.Context, file string, patch data.LivePatch, receipt Receipt) (Receipt, error) {
	if runtime.GOOS == "windows" {
		return receipt, fmt.Errorf("in-place recipe replay requires a qualified exclusive workbook lock")
	}
	client := officecli.Client{}
	var result TargetResult
	err := staging.EditOfficeFile(ctx, file, func(working string) error {
		if patch.PreviewID != "" {
			hash, err := savedWorkingHash(ctx, working)
			if err != nil {
				return err
			}
			id, err := savedPreviewID(patch.PreviewRecipe, []savedPreviewTarget{{Path: file, Hash: hash}})
			if err != nil {
				return err
			}
			if id != patch.PreviewID {
				return errStalePreview
			}
		}
		plan, err := prepareSaved(ctx, working, patch)
		if err != nil {
			return err
		}
		if err := writeSaved(ctx, &client, working, patch, plan); err != nil {
			return err
		}
		result = plan.describe(TargetResult{Workbook: file, Output: file})
		return nil
	})
	if err != nil {
		return receipt, err
	}
	receipt.Targets = []TargetResult{result}
	receipt.OfficeCLICalls = client.Calls
	receipt.PreviewID = patch.PreviewID
	return receipt, nil
}

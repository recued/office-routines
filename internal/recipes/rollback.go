package recipes

import (
	"fmt"
	"os"
	"path/filepath"

	"officeroutines/internal/publish"
)

type RollbackExport struct {
	Directory        string   `json:"directory"`
	Recipes          int      `json:"recipes"`
	SkippedLiveExcel []string `json:"skipped_live_excel,omitempty"`
	SkippedSum       []string `json:"skipped_sum,omitempty"`
}

// ExportRollback publishes copies readable by versions preceding recipe descriptions.
func (library Library) ExportRollback(directory string) (RollbackExport, error) {
	destination, err := filepath.Abs(directory)
	if err != nil {
		return RollbackExport{}, err
	}
	names, err := library.Names()
	if err != nil {
		return RollbackExport{}, err
	}
	staged, err := os.MkdirTemp(filepath.Dir(destination), ".recipe-rollback-")
	if err != nil {
		return RollbackExport{}, err
	}
	defer os.RemoveAll(staged)
	copyLibrary := Library{directory: staged}
	result := RollbackExport{Directory: destination}
	for _, name := range names {
		recipe, err := library.Load(name)
		if err != nil {
			return RollbackExport{}, fmt.Errorf("export recipe %q: %w", name, err)
		}
		if recipe.RequiresLiveExcel() {
			result.SkippedLiveExcel = append(result.SkippedLiveExcel, name)
			continue
		}
		if recipe.Sum != nil || len(recipe.Sums) != 0 {
			result.SkippedSum = append(result.SkippedSum, name)
			continue
		}
		recipe.Description = ""
		if err := copyLibrary.Save(name, recipe); err != nil {
			return RollbackExport{}, fmt.Errorf("export recipe %q: %w", name, err)
		}
		result.Recipes++
	}
	if err := publish.MoveNew(staged, destination); err != nil {
		return RollbackExport{}, fmt.Errorf("publish rollback recipe library: %w", err)
	}
	return result, nil
}

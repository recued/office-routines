package recipes

import (
	"context"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"errors"
	"io"
	"os"
)

var errStalePreview = errors.New("this recipe preview is out of date. Preview the targets again")

func previewRecipeKey(options Options, recipe Recipe) (string, error) {
	return previewHash(struct {
		Version    int
		Name       string
		Recipe     Recipe
		Parameters map[string]any `json:",omitempty"`
		InPlace    bool
	}{1, options.Name, recipe, options.Parameters, options.InPlace})
}

type savedPreviewTarget struct {
	Path string
	Hash string
}

func savedPreviewID(recipe string, targets []savedPreviewTarget) (string, error) {
	return previewHash(struct {
		Recipe  string
		Targets []savedPreviewTarget
	}{recipe, targets})
}

func previewHash(value any) (string, error) {
	raw, err := json.Marshal(value)
	if err != nil {
		return "", err
	}
	sum := sha256.Sum256(raw)
	return hex.EncodeToString(sum[:]), nil
}

func hashSavedWorkbook(ctx context.Context, source *os.File, size int64) (string, error) {
	hash := sha256.New()
	reader := io.NewSectionReader(source, 0, size)
	buffer := make([]byte, 128<<10)
	for remaining := size; remaining > 0; {
		if err := ctx.Err(); err != nil {
			return "", err
		}
		count, err := io.ReadFull(reader, buffer[:min(remaining, int64(len(buffer)))])
		if err != nil {
			return "", err
		}
		_, _ = hash.Write(buffer[:count])
		remaining -= int64(count)
	}
	return hex.EncodeToString(hash.Sum(nil)), nil
}

func savedWorkingHash(ctx context.Context, path string) (string, error) {
	file, err := os.Open(path)
	if err != nil {
		return "", err
	}
	defer file.Close()
	info, err := file.Stat()
	if err != nil {
		return "", err
	}
	return hashSavedWorkbook(ctx, file, info.Size())
}

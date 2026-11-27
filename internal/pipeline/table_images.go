package pipeline

import (
	"crypto/sha256"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"slices"
	"strings"

	"officeroutines/internal/staging"
)

type stagedImage struct {
	path   string
	size   int64
	digest [sha256.Size]byte
}

func imageColumnIndexes(table relation, names []string, keys []int) ([]int, error) {
	var indexes []int
	for _, name := range names {
		index, err := table.column(name)
		if err != nil {
			return nil, err
		}
		if slices.Contains(indexes, index) || slices.Contains(keys, index) || table.columns[index].Type != "text" {
			return nil, fmt.Errorf("image column %q must be a distinct non-key text column", name)
		}
		indexes = append(indexes, index)
	}
	return indexes, nil
}

func stageImage(root *os.Root, area *staging.Area, name string) (stagedImage, error) {
	path := filepath.FromSlash(name)
	extension := strings.ToLower(filepath.Ext(path))
	if !filepath.IsLocal(path) || (extension != ".png" && extension != ".jpg" && extension != ".jpeg") {
		return stagedImage{}, fmt.Errorf("image path %q must name a local PNG or JPEG in the input directory", name)
	}
	info, err := root.Stat(path)
	if err != nil {
		return stagedImage{}, err
	}
	if !info.Mode().IsRegular() || info.Size() == 0 {
		return stagedImage{}, fmt.Errorf("image %q must be a nonempty regular file", name)
	}
	source, err := root.Open(path)
	if err != nil {
		return stagedImage{}, err
	}
	defer source.Close()
	opened, err := source.Stat()
	if err != nil {
		return stagedImage{}, err
	}
	if !os.SameFile(info, opened) {
		return stagedImage{}, fmt.Errorf("image %q changed before reading", name)
	}
	target, err := area.Create("image-*" + extension)
	if err != nil {
		return stagedImage{}, err
	}
	digest := sha256.New()
	count, err := io.CopyN(io.MultiWriter(target, digest), source, info.Size())
	if err := errors.Join(err, target.Close()); err != nil {
		return stagedImage{}, err
	}
	current, err := source.Stat()
	if err != nil {
		return stagedImage{}, err
	}
	if current.Size() != info.Size() || current.ModTime() != info.ModTime() {
		return stagedImage{}, fmt.Errorf("image %q changed while preparing the workbook update", name)
	}
	return stagedImage{path: target.Name(), size: count, digest: [sha256.Size]byte(digest.Sum(nil))}, nil
}

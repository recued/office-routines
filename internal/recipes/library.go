package recipes

import (
	"bytes"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strings"

	"officeroutines/internal/appconfig"
	"officeroutines/internal/data"
	"officeroutines/internal/ooxml"
	"officeroutines/internal/publish"
)

type Library struct{ directory string }

// BatchRunsDirectory keeps batch receipts next to the configured recipe library.
func (library Library) BatchRunsDirectory() string {
	return filepath.Join(library.directory, "batch-runs")
}

func Open(directory string) (Library, error) {
	if directory == "" {
		directory = appconfig.Env("RECIPES")
	}
	if directory == "" {
		path, err := appconfig.UserPath("recipes")
		if err != nil {
			return Library{}, err
		}
		directory = path
	}
	directory, err := filepath.Abs(directory)
	return Library{directory: directory}, err
}

func (library Library) Names() ([]string, error) {
	names := []string{}
	entries, err := os.ReadDir(library.directory)
	if errors.Is(err, os.ErrNotExist) {
		return names, nil
	}
	if err != nil {
		return nil, err
	}
	for _, entry := range entries {
		name, found := strings.CutSuffix(entry.Name(), ".json")
		if found && entry.Type().IsRegular() && namePattern.MatchString(name) {
			names = append(names, name)
		}
	}
	return names, nil
}

func (library Library) NamesFor(app ooxml.App) ([]string, error) {
	names, err := library.Names()
	if err != nil {
		return nil, err
	}
	matches := names[:0]
	for _, name := range names {
		recipe, err := library.Load(name)
		if err == nil && recipe.Host() == app {
			matches = append(matches, name)
		}
	}
	return matches, nil
}

func Decode(source io.Reader) (Recipe, error) {
	var recipe Recipe
	raw, err := io.ReadAll(io.LimitReader(source, data.MaxLivePatchBytes+1))
	if err != nil {
		return recipe, err
	}
	if len(raw) > data.MaxLivePatchBytes {
		return recipe, fmt.Errorf("recipe exceeds %d bytes", data.MaxLivePatchBytes)
	}
	decoder := json.NewDecoder(bytes.NewReader(raw))
	decoder.DisallowUnknownFields()
	if err := decoder.Decode(&recipe); err != nil {
		return recipe, err
	}
	if err := decoder.Decode(new(any)); err != io.EOF {
		return recipe, fmt.Errorf("expected one recipe object")
	}
	return recipe, recipe.Validate()
}

func (library Library) Load(name string) (Recipe, error) {
	path, err := library.path(name)
	if err != nil {
		return Recipe{}, err
	}
	info, err := os.Lstat(path)
	if err != nil {
		return Recipe{}, err
	}
	if !info.Mode().IsRegular() {
		return Recipe{}, fmt.Errorf("recipe %q must be a regular file", name)
	}
	f, err := os.Open(path)
	if err != nil {
		return Recipe{}, err
	}
	defer f.Close()
	current, err := f.Stat()
	if err != nil || !os.SameFile(info, current) {
		return Recipe{}, fmt.Errorf("recipe %q changed while opening it", name)
	}
	return Decode(f)
}

func (library Library) Save(name string, recipe Recipe) error {
	path, err := library.path(name)
	if err != nil {
		return err
	}
	if err := recipe.Validate(); err != nil {
		return err
	}
	content, err := json.Marshal(recipe)
	if err != nil {
		return err
	}
	if len(content)+1 > data.MaxLivePatchBytes {
		return fmt.Errorf("recipe exceeds %d bytes", data.MaxLivePatchBytes)
	}
	if err := os.MkdirAll(library.directory, 0o700); err != nil {
		return err
	}
	f, err := os.CreateTemp(library.directory, ".recipe-")
	if err != nil {
		return err
	}
	defer os.Remove(f.Name())
	_, err = f.Write(append(content, '\n'))
	if err == nil {
		err = f.Sync()
	}
	if err := errors.Join(err, f.Close()); err != nil {
		return err
	}
	if err := publish.MoveNew(f.Name(), path); errors.Is(err, os.ErrExist) {
		return fmt.Errorf("recipe %q already exists", name)
	} else {
		return err
	}
}

func (library Library) Delete(name string) error {
	path, err := library.path(name)
	if err != nil {
		return err
	}
	info, err := os.Lstat(path)
	if err != nil {
		return err
	}
	if !info.Mode().IsRegular() {
		return fmt.Errorf("recipe %q must be a regular file", name)
	}
	return os.Remove(path)
}

func (library Library) path(name string) (string, error) {
	if !namePattern.MatchString(name) {
		return "", fmt.Errorf("choose a recipe name with up to 64 letters, digits, hyphens, or underscores")
	}
	return filepath.Join(library.directory, name+".json"), nil
}

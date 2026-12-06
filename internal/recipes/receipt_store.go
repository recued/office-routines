package recipes

import (
	"crypto/rand"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"sort"
	"time"

	"officeroutines/internal/publish"
)

type Run struct {
	ID        string     `json:"id"`
	Recipe    string     `json:"recipe"`
	Status    string     `json:"status"`
	Started   time.Time  `json:"started"`
	Finished  *time.Time `json:"finished,omitempty"`
	Workbook  string     `json:"workbook,omitempty"`
	Output    string     `json:"output,omitempty"`
	Files     int        `json:"files,omitempty"`
	Cells     int        `json:"cells,omitempty"`
	Selection string     `json:"selection,omitempty"`
	Message   string     `json:"message,omitempty"`
	Origin    string     `json:"origin"`
	Instance  string     `json:"instance"`
}

func (library Library) StartRun(options Options, origin, instance string) (Run, error) {
	return library.StartRunWithID(options, origin, instance, "")
}

func (library Library) StartRunWithID(options Options, origin, instance, id string) (Run, error) {
	if !namePattern.MatchString(options.Name) {
		return Run{}, fmt.Errorf("choose a named recipe to run")
	}
	if id == "" {
		id = rand.Text()
	}
	if !namePattern.MatchString(id) {
		return Run{}, fmt.Errorf("choose a run ID with up to 64 letters, digits, hyphens, or underscores")
	}
	run := Run{ID: id, Recipe: options.Name, Status: "running", Started: time.Now().UTC(),
		Workbook: options.Workbook, Files: len(options.Files), Origin: origin, Instance: instance}
	if options.Document != "" {
		run.Workbook = options.Document
	}
	if options.InPlace && len(options.Files) == 1 {
		var err error
		run.Workbook, err = filepath.Abs(options.Files[0])
		if err != nil {
			return Run{}, err
		}
	}
	if options.Output != "" {
		var err error
		run.Output, err = filepath.Abs(options.Output)
		if err != nil {
			return Run{}, err
		}
	}
	return run, library.writeRun(run, false)
}

// ReadRun checks the persisted outcome, including after the caller reconnects.
func (library Library) ReadRun(id, instance string) (Run, error) {
	if !namePattern.MatchString(id) {
		return Run{}, fmt.Errorf("invalid recipe run ID")
	}
	run, err := readRun(filepath.Join(library.directory, "runs", id+".json"))
	if err != nil {
		return Run{}, err
	}
	if run.ID != id {
		return Run{}, fmt.Errorf("recipe run ID differs from its record")
	}
	if run.Status == "running" && run.Instance != instance {
		run.Status = "unconfirmed"
		run.Message = "The originating session has not saved a final result. Inspect the results folder or workbook before retrying."
	}
	return run, nil
}

func (library Library) FinishRun(run Run, receipt Receipt, result error, uncertain bool) error {
	finished := time.Now().UTC()
	run.Finished = &finished
	if result == nil {
		run.Status = "verified"
		for _, target := range receipt.Targets {
			run.Cells += target.Cells
			if target.Selection != "" {
				run.Selection = target.Selection
			}
		}
	} else {
		run.Status = "failed"
		if uncertain {
			run.Status = "unconfirmed"
		}
		message := result.Error()
		run.Message = message[:min(len(message), 4096)]
	}
	return library.writeRun(run, true)
}

func (library Library) RecentRuns(origin, instance string) ([]Run, error) {
	folder := filepath.Join(library.directory, "runs")
	entries, err := os.ReadDir(folder)
	if errors.Is(err, os.ErrNotExist) {
		return []Run{}, nil
	}
	if err != nil {
		return nil, err
	}
	type record struct {
		name    string
		updated time.Time
	}
	records := make([]record, 0, len(entries))
	for _, entry := range entries {
		if filepath.Ext(entry.Name()) != ".json" || !entry.Type().IsRegular() {
			continue
		}
		info, err := entry.Info()
		if err != nil {
			return nil, err
		}
		records = append(records, record{name: entry.Name(), updated: info.ModTime()})
	}
	sort.Slice(records, func(i, j int) bool { return records[j].updated.Before(records[i].updated) })
	runs := make([]Run, 0, min(20, len(records)))
	for _, record := range records[:min(20, len(records))] {
		run, err := readRun(filepath.Join(folder, record.name))
		if err != nil {
			return nil, err
		}
		if run.Status == "running" && run.Origin == origin && run.Instance != instance {
			run.Status = "unconfirmed"
			run.Message = "The companion restarted before it saved the result. Inspect the results folder or workbook before retrying."
		}
		runs = append(runs, run)
	}
	return runs, nil
}

func readRun(path string) (Run, error) {
	var run Run
	info, err := os.Lstat(path)
	if err != nil {
		return run, err
	}
	if !info.Mode().IsRegular() {
		return run, fmt.Errorf("recipe run record must be a regular file")
	}
	f, err := os.Open(path)
	if err != nil {
		return run, err
	}
	defer f.Close()
	current, err := f.Stat()
	if err != nil || !os.SameFile(info, current) {
		return run, fmt.Errorf("recipe run record changed while opening it")
	}
	err = json.NewDecoder(io.LimitReader(f, 32<<10)).Decode(&run)
	return run, err
}

func (library Library) writeRun(run Run, replace bool) error {
	payload, err := json.Marshal(run)
	if err != nil {
		return err
	}
	if len(payload) > 32<<10 {
		return fmt.Errorf("recipe run record is too large")
	}
	folder := filepath.Join(library.directory, "runs")
	if err := os.MkdirAll(folder, 0o700); err != nil {
		return err
	}
	file, err := os.CreateTemp(folder, ".run-")
	if err != nil {
		return err
	}
	defer os.Remove(file.Name())
	_, err = file.Write(payload)
	if err == nil {
		err = file.Sync()
	}
	if err := errors.Join(err, file.Close()); err != nil {
		return err
	}
	path := filepath.Join(folder, run.ID+".json")
	if replace {
		return os.Rename(file.Name(), path)
	}
	return publish.MoveNew(file.Name(), path)
}

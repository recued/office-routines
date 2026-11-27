package documentbatch

import (
	"crypto/rand"
	"crypto/sha256"
	"encoding/hex"
	"encoding/json"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"time"

	"officeroutines/internal/appconfig"
	"officeroutines/internal/publish"
)

// Receipt records one change: the file, the channel that ran it (saved or
// live), whether the change was saved, and how it ended.
type Receipt struct {
	RunID    string     `json:"run_id"`
	File     string     `json:"file"`
	Backend  string     `json:"backend,omitempty"`
	Saved    bool       `json:"saved,omitempty"`
	Started  time.Time  `json:"started"`
	Finished *time.Time `json:"finished,omitempty"`
	Outcome
}

type Store struct {
	Directory string
	Instance  string
}

type record struct {
	Receipt
	Instance string `json:"instance"`
	Digest   string `json:"request_sha256"`
}

// Run reserves id before perform runs, then records what perform reports. A
// repeated id with the same request returns the recorded outcome without
// running perform again, including a run whose process ended before it
// recorded one. The same id with another request is refused.
func (store Store) Run(id, file string, request any, perform func() Receipt) (Receipt, error) {
	if !runName.MatchString(id) {
		return Receipt{}, fmt.Errorf("invalid document batch run ID")
	}
	encoded, err := json.Marshal(request)
	if err != nil {
		return Receipt{}, err
	}
	digest := sha256.Sum256(encoded)
	entry := record{
		Receipt:  Receipt{RunID: id, File: file, Started: time.Now().UTC(), Outcome: Outcome{Status: "running"}},
		Instance: store.Instance, Digest: hex.EncodeToString(digest[:]),
	}
	if err := store.write(entry, false); err != nil {
		if !errors.Is(err, os.ErrExist) {
			return Receipt{}, err
		}
		existing, err := store.read(id)
		if err != nil {
			return Receipt{}, err
		}
		if existing.Digest != entry.Digest {
			return Receipt{}, fmt.Errorf("run ID %q belongs to a different batch", id)
		}
		return store.outcome(existing), nil
	}
	finished := perform()
	now := time.Now().UTC()
	entry.Finished = &now
	entry.Backend, entry.Saved, entry.Outcome = finished.Backend, finished.Saved, finished.Outcome
	if finished.File != "" {
		entry.File = finished.File
	}
	// Keep the recovery record small and avoid persisting cells read as part
	// of a batch. The original response includes the individual results.
	entry.Results = nil
	entry.Message = entry.Message[:min(len(entry.Message), 4096)]
	if err := store.write(entry, true); err != nil {
		entry.Status = Unconfirmed
		entry.Message = fmt.Sprintf("could not persist the outcome of batch %q: %v", id, err)
		return entry.Receipt, nil
	}
	entry.Results = finished.Results
	return entry.Receipt, nil
}

// NewRunID returns a random run ID.
func NewRunID() string { return rand.Text() }

// Read returns the recorded outcome of a run.
func (store Store) Read(id string) (Receipt, error) {
	entry, err := store.read(id)
	if errors.Is(err, os.ErrNotExist) {
		return Receipt{}, fmt.Errorf("no change with run ID %q is recorded", id)
	}
	if err != nil {
		return Receipt{}, err
	}
	return store.outcome(entry), nil
}

func (store Store) outcome(entry record) Receipt {
	if entry.Status == "running" && entry.Instance != store.Instance {
		entry.Status = Unconfirmed
		entry.Message = "The process that started this batch has not recorded a final outcome."
	}
	return entry.Receipt
}

func (store Store) read(id string) (record, error) {
	var entry record
	if !runName.MatchString(id) {
		return entry, fmt.Errorf("invalid document batch run ID")
	}
	payload, _, err := appconfig.ReadPrivateFile(filepath.Join(store.Directory, id+".json"), 32<<10)
	if err != nil {
		return entry, err
	}
	if err := json.Unmarshal(payload, &entry); err != nil {
		return entry, err
	}
	if entry.RunID != id {
		return record{}, fmt.Errorf("batch run ID differs from its record")
	}
	return entry, nil
}

func (store Store) write(entry record, replace bool) error {
	if err := os.MkdirAll(store.Directory, 0o700); err != nil {
		return err
	}
	file, err := appconfig.CreatePrivateTemp(store.Directory, ".batch-")
	if err != nil {
		return err
	}
	defer os.Remove(file.Name())
	err = json.NewEncoder(file).Encode(entry)
	if err == nil {
		err = file.Sync()
	}
	if err := errors.Join(err, file.Close()); err != nil {
		return err
	}
	path := filepath.Join(store.Directory, entry.RunID+".json")
	if replace {
		return os.Rename(file.Name(), path)
	}
	return publish.MoveNew(file.Name(), path)
}

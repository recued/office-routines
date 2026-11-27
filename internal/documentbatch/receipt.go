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

type Receipt struct {
	RunID    string     `json:"run_id"`
	File     string     `json:"file"`
	Backend  string     `json:"backend"`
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

func (request *Request) AssignRunID() {
	if request.RunID == "" {
		request.RunID = rand.Text()
	}
}

// Run reserves the ID before dispatch. A repeated ID recovers the original
// outcome, including an interrupted run, without executing the commands again.
func (store Store) Run(request Request, perform func() Outcome) (Receipt, error) {
	request.AssignRunID()
	if !runName.MatchString(request.RunID) {
		return Receipt{}, fmt.Errorf("invalid document batch run ID")
	}
	encoded, err := json.Marshal(request)
	if err != nil {
		return Receipt{}, err
	}
	digest := sha256.Sum256(encoded)
	entry := record{
		Receipt: Receipt{RunID: request.RunID, File: request.File, Backend: request.Backend, Started: time.Now().UTC(),
			Outcome: Outcome{Status: "running"}},
		Instance: store.Instance, Digest: hex.EncodeToString(digest[:]),
	}
	if err := store.write(entry, false); err != nil {
		if !errors.Is(err, os.ErrExist) {
			return Receipt{}, err
		}
		existing, err := store.read(request.RunID)
		if err != nil {
			return Receipt{}, err
		}
		if existing.Digest != entry.Digest {
			return Receipt{}, fmt.Errorf("run ID %q belongs to a different batch", request.RunID)
		}
		return store.outcome(existing), nil
	}
	finished := perform()
	now := time.Now().UTC()
	entry.Finished = &now
	entry.Outcome = finished
	// Keep the recovery record small and avoid persisting cells read as part
	// of a batch. The original response includes the individual results.
	entry.Results = nil
	entry.Message = entry.Message[:min(len(entry.Message), 4096)]
	if err := store.write(entry, true); err != nil {
		entry.Status = Unconfirmed
		entry.Message = fmt.Sprintf("could not persist the outcome of batch %q: %v", request.RunID, err)
		return entry.Receipt, nil
	}
	entry.Results = finished.Results
	return entry.Receipt, nil
}

func (store Store) Read(id string) (Receipt, error) {
	entry, err := store.read(id)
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

package documentbatch

import (
	"strings"
	"testing"
)

func TestARunIDRecordsOneChange(t *testing.T) {
	store := Store{Directory: t.TempDir(), Instance: "first"}
	ran := 0
	perform := func() Receipt {
		ran++
		return Receipt{Backend: "saved", Saved: true, Outcome: Outcome{Status: Verified, Message: "note"}}
	}
	request := map[string]string{"file": "/book.xlsx", "value": "x"}
	first, err := store.Run("edit-1", "/book.xlsx", request, perform)
	if err != nil || first.Status != Verified || !first.Saved || first.Finished == nil {
		t.Fatalf("first run = %+v, %v", first, err)
	}
	again, err := store.Run("edit-1", "/book.xlsx", request, perform)
	if err != nil || again.Status != Verified || ran != 1 {
		t.Fatalf("a repeated run ID ran again (%d) or lost its outcome: %+v, %v", ran, again, err)
	}
	if _, err := store.Run("edit-1", "/book.xlsx", map[string]string{"file": "/book.xlsx", "value": "y"}, perform); err == nil ||
		!strings.Contains(err.Error(), "different batch") || ran != 1 {
		t.Fatalf("the run ID of another change was reused: %v", err)
	}
	if _, err := store.Run("../escape", "/book.xlsx", request, perform); err == nil {
		t.Fatal("accepted a run ID that is not a name")
	}
	if _, err := store.Read("missing"); err == nil || !strings.Contains(err.Error(), "no change with run ID") {
		t.Fatalf("reading an unknown run: %v", err)
	}
}

func TestARunWhoseProcessEndedReadsAsUnconfirmed(t *testing.T) {
	directory := t.TempDir()
	interrupted := Store{Directory: directory, Instance: "ended"}
	// The entry is reserved before the change runs; write it as the process
	// that stopped mid-change left it.
	if err := interrupted.write(record{Receipt: Receipt{RunID: "edit-9", File: "/deck.pptx", Outcome: Outcome{Status: "running"}},
		Instance: "ended", Digest: "x"}, false); err != nil {
		t.Fatal(err)
	}
	if running, err := interrupted.Read("edit-9"); err != nil || running.Status != "running" {
		t.Fatalf("the same process reads its own run as running: %+v, %v", running, err)
	}
	later := Store{Directory: directory, Instance: "next"}
	if receipt, err := later.Read("edit-9"); err != nil || receipt.Status != Unconfirmed || !strings.Contains(receipt.Message, "final outcome") {
		t.Fatalf("an abandoned run = %+v, %v", receipt, err)
	}
}

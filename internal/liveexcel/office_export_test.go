package liveexcel_test

import (
	"bytes"
	"context"
	"strings"
	"testing"
	"time"

	"github.com/coder/websocket"
	"github.com/coder/websocket/wsjson"

	"officeroutines/internal/liveexcel"
)

type exportWire struct {
	Type   string
	ID     string
	Office *struct{ Format string }
}

type exportOutcome struct {
	data    []byte
	written int64
	err     error
}

// A document open with its pane is handed over slice by slice, in order, and
// a pane that hands it over wrongly fails the export.
func TestAnOpenDocumentIsHandedOverInOrder(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 10*time.Second)
	defer cancel()
	root := t.TempDir()
	path := put(t, root, "Letter.docx", "local document identity")
	service := newCompanion(t, ctx, root)
	pane, ready := service.hello(t, ctx, map[string]any{"protocol": 1, "app": "word", "document": path, "office_commands": true, "pair_code": service.pair})
	if ready.Type != "ready" {
		t.Fatalf("Word pane registration = %s, %s", ready.Type, ready.Message)
	}
	client := liveexcel.NewClient(service.path)
	defer client.Close()
	export := func(format string) chan exportOutcome {
		done := make(chan exportOutcome, 1)
		go func() {
			var received bytes.Buffer
			written, err := client.Export(ctx, path, format, func(slice []byte) error {
				received.Write(slice)
				return nil
			})
			done <- exportOutcome{received.Bytes(), written, err}
		}()
		return done
	}
	answer := func(conn *websocket.Conn, format string, slices [][]byte, order []int, total int) {
		t.Helper()
		var command exportWire
		if err := wsjson.Read(ctx, conn, &command); err != nil || command.Type != "office-export" || command.Office == nil || command.Office.Format != format {
			t.Fatalf("expected an export as %s, got %+v, %v", format, command, err)
		}
		for _, index := range order {
			if err := wsjson.Write(ctx, conn, map[string]any{"type": "export", "id": command.ID, "slice_index": index,
				"slice_count": len(slices), "data": slices[index]}); err != nil {
				t.Fatal(err)
			}
		}
		if err := wsjson.Write(ctx, conn, map[string]any{"type": "done", "id": command.ID,
			"export": map[string]any{"bytes": total, "slices": len(slices)}}); err != nil {
			t.Fatal(err)
		}
	}
	slices := [][]byte{[]byte("%PDF-1.7 "), []byte("page one "), []byte("%%EOF")}

	outcome := export("pdf")
	answer(pane, "pdf", slices, []int{0, 1, 2}, 23)
	if got := <-outcome; got.err != nil || string(got.data) != "%PDF-1.7 page one %%EOF" || got.written != 23 {
		t.Fatalf("export = %q, %d, %v", got.data, got.written, got.err)
	}
	outcome = export("document")
	answer(pane, "document", slices, []int{1, 0, 2}, 23)
	if got := <-outcome; got.err == nil || !strings.Contains(got.err.Error(), "out of order") {
		t.Fatalf("slices out of order = %v", got.err)
	}
	outcome = export("document")
	answer(pane, "document", slices, []int{0, 1}, 18)
	if got := <-outcome; got.err == nil || !strings.Contains(got.err.Error(), "2 of 3 parts") {
		t.Fatalf("a missing slice = %v", got.err)
	}
}

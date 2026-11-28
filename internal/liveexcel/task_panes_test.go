package liveexcel_test

import (
	"context"
	"testing"
	"time"

	"officeroutines/internal/liveexcel"
)

// The companion names the add-in each app loads its pane from, read from the
// manifests the installs keep beside the pane.
func TestTheCompanionNamesTheAddInEachAppLoadsItsPaneFrom(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 10*time.Second)
	defer cancel()
	dir := t.TempDir()
	put(t, dir, "powerpoint-manifest.xml", `<?xml version="1.0" encoding="UTF-8"?>`+
		`<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"><Id>be59a759-cc73-4a3f-b603-2bf041c471c5</Id><Version>0.1.0.0</Version></OfficeApp>`)
	put(t, dir, "word-manifest.xml", `<OfficeApp><Id></Id></OfficeApp>`)
	service := newCompanion(t, ctx, dir)
	client := liveexcel.NewClient(service.path)
	pane, ok, err := client.TaskPane(ctx, "/decks/Deck.pptx")
	if err != nil || !ok || pane.ID != "be59a759-cc73-4a3f-b603-2bf041c471c5" || pane.Version != "0.1.0.0" {
		t.Fatalf("PowerPoint = %+v, %v, %v", pane, ok, err)
	}
	for _, file := range []string{"/docs/Letter.docx", "/books/Book.xlsx", "/notes/readme.txt"} {
		if pane, ok, err := client.TaskPane(ctx, file); err != nil || ok {
			t.Errorf("%s = %+v, %v, %v; want none", file, pane, ok, err)
		}
	}
}

func TestACompanionWithNoManifestsNamesNoAddIn(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 10*time.Second)
	defer cancel()
	service := newCompanion(t, ctx, t.TempDir())
	if pane, ok, err := liveexcel.NewClient(service.path).TaskPane(ctx, "/decks/Deck.pptx"); err != nil || ok {
		t.Fatalf("no manifests = %+v, %v, %v", pane, ok, err)
	}
}

package liveexcel

import (
	"slices"
	"strings"
	"testing"

	"officeroutines/internal/ooxml"
)

// A PowerPoint that cannot copy a slide refuses live removals, so its listing
// says so before anything tries one.
func TestAPowerPointListingSaysWhenItRefusesRemovals(t *testing.T) {
	for _, copies := range []bool{false, true} {
		doc := (&peer{file: "/decks/Deck.pptx", app: ooxml.SlidesApp, officeCommands: true, slideCopies: copies}).describe()
		if !slices.Contains(doc.Commands, "remove") {
			t.Fatalf("slide copies %v: commands = %v", copies, doc.Commands)
		}
		if refused := strings.Contains(doc.Note, "PowerPointApi 1.8"); refused == copies {
			t.Fatalf("slide copies %v: note = %q", copies, doc.Note)
		}
	}
}

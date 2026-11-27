package officecmd

import (
	"encoding/json"
	"testing"

	"officeroutines/internal/officecli"
)

func TestASavedChangeMustReadBackAfterReopening(t *testing.T) {
	set := Command{Command: "set", Path: "/Sheet1/A1", Props: []Prop{{Name: "value", Text: text("x")}}}
	items := verificationItems([]Command{set, set, {Command: "get", Path: "/Sheet1/B1"}})
	if len(items) != 2 || items[0]["command"] != "view" || items[1]["path"] != "/Sheet1/A1" {
		t.Fatalf("readback of a batch of sets = %v", items)
	}
	// After a structural command an earlier path can name another element.
	if structural := verificationItems([]Command{set, {Command: "remove", Path: "/Sheet1/A2"}}); len(structural) != 1 {
		t.Fatalf("readback of a structural batch = %v", structural)
	}

	outline := func(file, body string) officecli.CommandResult {
		encoded, _ := json.Marshal("File: " + file + "\n" + body)
		return officecli.CommandResult{Success: true, Output: encoded}
	}
	cell := func(value string) officecli.CommandResult {
		return officecli.CommandResult{Success: true, Output: json.RawMessage(`{"text":"` + value + `"}`)}
	}
	saved := []officecli.CommandResult{outline(".book.batch-1.xlsx", "Sheet1"), cell("x")}
	for name, reopened := range map[string][]officecli.CommandResult{
		"the same":                   {outline("book.xlsx", "Sheet1"), cell("x")},
		"a cell that changed":        {outline("book.xlsx", "Sheet1"), cell("y")},
		"an outline that changed":    {outline("book.xlsx", "Sheet2"), cell("x")},
		"a read that failed":         {outline("book.xlsx", "Sheet1"), {Success: false}},
		"a readback that is missing": {outline("book.xlsx", "Sheet1")},
	} {
		if got, want := sameReadback(saved, reopened), name == "the same"; got != want {
			t.Errorf("%s: sameReadback = %v", name, got)
		}
	}
}

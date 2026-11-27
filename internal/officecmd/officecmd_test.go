package officecmd

import (
	"context"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"officeroutines/internal/filescope"
	"officeroutines/internal/officecli"
)

func text(value string) *string     { return &value }
func number(value float64) *float64 { return &value }
func index(value int) *int          { return &value }

func TestCommandsTakeOnlyTheirOwnFields(t *testing.T) {
	for name, command := range map[string]Command{
		"unknown verb":           {Command: "raw-set"},
		"get with props":         {Command: "get", Path: "/Sheet1/A1", Props: []Prop{{Name: "value", Text: text("x")}}},
		"set without props":      {Command: "set", Path: "/Sheet1/A1"},
		"set without path":       {Command: "set", Props: []Prop{{Name: "value", Text: text("x")}}},
		"add without type":       {Command: "add", Parent: "/body"},
		"add with two positions": {Command: "add", Parent: "/body", Type: "paragraph", Index: index(0), After: "/body/p[1]"},
		"negative index":         {Command: "move", Path: "/slide[1]", Index: index(-1)},
		"query without selector": {Command: "query"},
		"view writing a file":    {Command: "view", Mode: "pdf"},
		"swap without second":    {Command: "swap", Path: "/slide[1]"},
		"remove with a parent":   {Command: "remove", Path: "/body/p[1]", Parent: "/body"},
		"two values for a prop":  {Command: "set", Path: "/Sheet1/A1", Props: []Prop{{Name: "value", Text: text("1"), Number: number(1)}}},
		"no value for a prop":    {Command: "set", Path: "/Sheet1/A1", Props: []Prop{{Name: "value"}}},
		"repeated prop":          {Command: "set", Path: "/Sheet1/A1", Props: []Prop{{Name: "value", Text: text("1")}, {Name: "Value", Text: text("2")}}},
		"prop name with a space": {Command: "set", Path: "/Sheet1/A1", Props: []Prop{{Name: "a b", Text: text("1")}}},
		"path with a null":       {Command: "get", Path: "/Sheet1/A1\x00"},
		"depth beyond the bound": {Command: "get", Depth: index(MaxDepth + 1)},
	} {
		if err := command.validate(); err == nil {
			t.Errorf("%s: accepted %+v", name, command)
		}
	}
	for name, command := range map[string]Command{
		"get the root":     {Command: "get"},
		"get a range":      {Command: "get", Path: "/Sheet1/A1:C4", Depth: index(2)},
		"query":            {Command: "query", Selector: "paragraph[style=Heading1]"},
		"view text":        {Command: "view", Mode: "text"},
		"set a number":     {Command: "set", Path: "/Sheet1/B2", Props: []Prop{{Name: "value", Number: number(125)}}},
		"add a slide":      {Command: "add", Parent: "/", Type: "slide"},
		"copy a shape":     {Command: "add", Parent: "/slide[2]", From: "/slide[1]/shape[1]", Index: index(0)},
		"remove a row":     {Command: "remove", Path: "/Sheet1/row[3]"},
		"move a paragraph": {Command: "move", Path: "/body/p[3]", Before: "/body/p[1]"},
		"swap two slides":  {Command: "swap", Path: "/slide[1]", Path2: "/slide[2]"},
	} {
		if err := command.validate(); err != nil {
			t.Errorf("%s: %v", name, err)
		}
	}
	if !ReadOnly([]Command{{Command: "get"}, {Command: "query"}, {Command: "view"}}) ||
		ReadOnly([]Command{{Command: "get"}, {Command: "remove"}}) {
		t.Fatal("ReadOnly misclassified a command list")
	}
}

func TestSourcePropertiesLoadOnlyAllowedSavedFiles(t *testing.T) {
	allowed, outside := t.TempDir(), t.TempDir()
	logo := filepath.Join(allowed, "logo.png")
	secret := filepath.Join(outside, "secret.png")
	csv := filepath.Join(allowed, "rows.csv")
	for _, file := range []string{logo, secret, csv} {
		if err := os.WriteFile(file, []byte("x"), 0o600); err != nil {
			t.Fatal(err)
		}
	}
	scope, err := filescope.New([]string{allowed})
	if err != nil {
		t.Fatal(err)
	}
	ctx := scope.Context(t.Context())
	resolve := func(name, value string) (any, error) {
		return Prop{Name: name, Text: &value}.value(ctx)
	}
	canonical, err := filepath.EvalSymlinks(logo)
	if err != nil {
		t.Fatal(err)
	}
	if got, err := resolve("src", logo); err != nil || got != canonical {
		t.Fatalf("src inside the allowed folder = %v, %v", got, err)
	}
	// Each refusal must name its own cause: a URL that also fails as a missing
	// file would pass a bare "refused" check without the URL rule.
	for name, value := range map[string]string{
		"src":  secret,
		"data": secret,
		"path": filepath.Join(outside, "..", filepath.Base(outside), "secret.png"),
	} {
		if got, err := resolve(name, value); err == nil || !strings.Contains(err.Error(), "outside") {
			t.Errorf("%s=%q outside the allowed folder: %v, %v", name, value, got, err)
		}
	}
	for name, value := range map[string]string{
		"image":     "https://example.com/logo.png",
		"imagefill": "file:///etc/passwd",
		"SRC":       "ftp://example.com/x.png",
	} {
		if got, err := resolve(name, value); err == nil || !strings.Contains(err.Error(), "URL") {
			t.Errorf("%s=%q from a URL: %v, %v", name, value, got, err)
		}
	}
	for name, value := range map[string]string{
		"src":   "data:image/png;base64,iVBORw0KGgo=",
		"data":  "Region,Total;North,125",
		"path":  "circle",
		"text":  "/not/a/source/just/text",
		"value": "https://example.com is a cell's text",
	} {
		if got, err := resolve(name, value); err != nil || got != value {
			t.Errorf("%s=%q became %v, %v", name, value, got, err)
		}
	}
	if got, err := resolve("data", csv); err != nil || !strings.HasSuffix(got.(string), "rows.csv") {
		t.Fatalf("a CSV file in the allowed folder = %v, %v", got, err)
	}
	// Without a scope (a local stdio server), saved files anywhere load, but
	// URLs still do not.
	if _, err := (Prop{Name: "src", Text: &secret}).value(context.Background()); err != nil {
		t.Fatalf("unscoped saved file: %v", err)
	}
	url := "https://example.com/x.png"
	if _, err := (Prop{Name: "src", Text: &url}).value(context.Background()); err == nil || !strings.Contains(err.Error(), "URL") {
		t.Fatalf("an unscoped server and a URL: %v", err)
	}
}

func TestWritesWaitForOfficeToCloseTheFile(t *testing.T) {
	root := t.TempDir()
	for _, owner := range []string{"~$book.xlsx", "~$port.docx"} {
		dir := filepath.Join(root, owner)
		if err := os.Mkdir(dir, 0o700); err != nil {
			t.Fatal(err)
		}
		name := map[string]string{"~$book.xlsx": "book.xlsx", "~$port.docx": "report.docx"}[owner]
		file := filepath.Join(dir, name)
		if err := os.WriteFile(file, []byte("x"), 0o600); err != nil {
			t.Fatal(err)
		}
		if err := checkClosed(file); err != nil {
			t.Fatalf("closed %s refused: %v", name, err)
		}
		if err := os.WriteFile(filepath.Join(dir, owner), nil, 0o600); err != nil {
			t.Fatal(err)
		}
		if err := checkClosed(file); err == nil {
			t.Fatalf("%s open in Office accepted a write", name)
		}
	}
}

func TestRunChecksEverythingBeforeOfficeCLIStarts(t *testing.T) {
	// An unusable OfficeCLI path proves no command reached it.
	client := &officecli.Client{Path: filepath.Join(t.TempDir(), "missing-officecli")}
	root := t.TempDir()
	file := filepath.Join(root, "book.xlsx")
	if err := os.WriteFile(file, []byte("x"), 0o600); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(filepath.Join(root, "~$book.xlsx"), nil, 0o600); err != nil {
		t.Fatal(err)
	}
	set := []Command{{Command: "set", Path: "/Sheet1/A1", Props: []Prop{{Name: "value", Text: text("x")}}}}
	for name, call := range map[string]func() error{
		"no commands":        func() error { _, err := Run(t.Context(), client, file, nil); return err },
		"a text file":        func() error { _, err := Run(t.Context(), client, filepath.Join(root, "notes.txt"), set); return err },
		"a missing file":     func() error { _, err := Run(t.Context(), client, filepath.Join(root, "missing.xlsx"), set); return err },
		"open in Office":     func() error { _, err := Run(t.Context(), client, file, set); return err },
		"an invalid batch":   func() error { _, err := Run(t.Context(), client, file, []Command{{Command: "install"}}); return err },
		"create over a file": func() error { _, err := Create(t.Context(), client, file); return err },
		"create a text file": func() error { _, err := Create(t.Context(), client, filepath.Join(root, "new.txt")); return err },
	} {
		if err := call(); err == nil || strings.Contains(err.Error(), "missing-officecli") {
			t.Errorf("%s: %v", name, err)
		}
	}
	if client.Calls != 0 {
		t.Fatalf("OfficeCLI was started %d times", client.Calls)
	}
}

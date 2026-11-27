// Package officecmd runs OfficeCLI's document commands on one saved Office
// file. It is the command set OfficeRoutines exposes to agents for reading and
// editing workbooks, documents, and decks element by element.
//
// Every call is one OfficeCLI batch: OfficeCLI applies all of its commands or
// none, then saves the file once, in place. A caller that wants to work on a
// copy names the copy's path.
package officecmd

import (
	"context"
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"regexp"
	"strings"

	"officeroutines/internal/filescope"
	"officeroutines/internal/officecli"
)

const (
	// MaxCommands bounds one batch.
	MaxCommands = 500
	// MaxProps bounds the properties of one command.
	MaxProps = 200
	// MaxPathLength bounds every path and selector.
	MaxPathLength = 4096
	// MaxTextLength bounds one text property value.
	MaxTextLength = 100_000
	// MaxDepth bounds get's child levels.
	MaxDepth = 8
)

// Prop is one element property. Exactly one of Text, Number, or Boolean is set.
type Prop struct {
	Name    string   `json:"name" jsonschema:"Property name, such as value, formula, text, bold, or fill. officeroutines_help lists each element's properties"`
	Text    *string  `json:"value,omitempty" jsonschema:"Text value, including numeric-looking text"`
	Number  *float64 `json:"number,omitempty" jsonschema:"Numeric value"`
	Boolean *bool    `json:"boolean,omitempty" jsonschema:"Boolean value"`
}

// Command is one document command. Fields apply only to the verbs named in
// their descriptions; a field set for another verb is refused.
type Command struct {
	Command  string `json:"command" jsonschema:"One of get, query, view, set, add, remove, move, or swap"`
	Path     string `json:"path,omitempty" jsonschema:"Element path for get, set, remove, move, and swap, such as /Sheet1/A1, /Sheet1/A1:C4, /body/p[1], or /slide[1]/shape[1]"`
	Parent   string `json:"parent,omitempty" jsonschema:"Parent path for add: a sheet such as /Sheet1, /body in a document, or / for a new slide"`
	Type     string `json:"type,omitempty" jsonschema:"Element type for add, such as row, cell, sheet, paragraph, table, slide, or shape"`
	Selector string `json:"selector,omitempty" jsonschema:"CSS-like selector for query, such as paragraph or cell"`
	From     string `json:"from,omitempty" jsonschema:"For add, the path of an element in the same file to copy"`
	To       string `json:"to,omitempty" jsonschema:"For move, the new parent path"`
	Path2    string `json:"path2,omitempty" jsonschema:"For swap, the second element path"`
	Index    *int   `json:"index,omitempty" jsonschema:"For add or move, the zero-based position under the parent"`
	After    string `json:"after,omitempty" jsonschema:"For add or move, place after this element path"`
	Before   string `json:"before,omitempty" jsonschema:"For add or move, place before this element path"`
	Mode     string `json:"mode,omitempty" jsonschema:"For view: text, annotated, outline, stats, or issues"`
	Depth    *int   `json:"depth,omitempty" jsonschema:"For get, the child levels to include (default 1)"`
	Props    []Prop `json:"props,omitempty" jsonschema:"For set and add, the properties to write"`
}

var (
	readVerbs  = map[string]bool{"get": true, "query": true, "view": true}
	writeVerbs = map[string]bool{"set": true, "add": true, "remove": true, "move": true, "swap": true}
	viewModes  = map[string]bool{"text": true, "annotated": true, "outline": true, "stats": true, "issues": true}
	extensions = map[string]bool{".docx": true, ".xlsx": true, ".pptx": true}
	// The fields each verb may carry, beyond command itself.
	verbFields = map[string][]string{
		"get":    {"path", "depth"},
		"query":  {"selector"},
		"view":   {"mode"},
		"set":    {"path", "props"},
		"add":    {"parent", "type", "from", "index", "after", "before", "props"},
		"remove": {"path"},
		"move":   {"path", "to", "index", "after", "before"},
		"swap":   {"path", "path2"},
	}
	// Properties whose value OfficeCLI loads as a file, URL, or data URI:
	// picture, media, 3D model, OLE, diagram, and Markdown sources, in-cell and
	// table-cell images, and shape image fills.
	sourceProps = map[string]bool{"src": true, "image": true, "imagefill": true}
	// Properties that load a file only when given a file: table data is inline
	// CSV or a CSV source, and path is an alias of src on some elements and an
	// enumerated value on others.
	maybeSourceProps = map[string]bool{"data": true, "path": true, "source": true}
	propName         = regexp.MustCompile(`^[A-Za-z][A-Za-z0-9._-]{0,127}$`)
	urlScheme        = regexp.MustCompile(`^[A-Za-z][A-Za-z0-9+.-]*:`)
	windowsDrive     = regexp.MustCompile(`^[A-Za-z]:[\\/]`)
)

// ReadOnly reports whether every command only reads.
func ReadOnly(commands []Command) bool {
	for _, command := range commands {
		if !readVerbs[command.Command] {
			return false
		}
	}
	return true
}

// Result reports one call: the file and each command's outcome. Live is true
// when the commands ran in the document open in Office.
type Result struct {
	File     string                    `json:"file"`
	Saved    bool                      `json:"saved"`
	Live     bool                      `json:"live,omitempty"`
	Results  []officecli.CommandResult `json:"results"`
	Summary  officecli.CommandSummary  `json:"summary"`
	Commands int                       `json:"commands"`
	Note     string                    `json:"note,omitempty"`
}

// Validate checks every command of a request.
func Validate(commands []Command) error {
	if len(commands) > MaxCommands {
		return fmt.Errorf("send at most %d commands", MaxCommands)
	}
	for i, command := range commands {
		if err := command.validate(); err != nil {
			return fmt.Errorf("command %d: %w", i+1, err)
		}
	}
	return nil
}

// Run applies commands to file as one batch. Commands that change the file
// require it to be closed in Office.
func Run(ctx context.Context, client *officecli.Client, file string, commands []Command) (Result, error) {
	if len(commands) == 0 {
		return Result{}, fmt.Errorf("send between 1 and %d commands", MaxCommands)
	}
	if err := Validate(commands); err != nil {
		return Result{}, err
	}
	path, err := savedFile(ctx, file)
	if err != nil {
		return Result{}, err
	}
	items := make([]map[string]any, len(commands))
	for i, command := range commands {
		if items[i], err = command.item(ctx); err != nil {
			return Result{}, fmt.Errorf("command %d: %w", i+1, err)
		}
	}
	readOnly := ReadOnly(commands)
	if !readOnly {
		// OfficeCLI opens the file exclusively while it writes, which is also
		// what keeps a concurrent recipe replay or batch out.
		if err := checkClosed(path); err != nil {
			return Result{}, err
		}
	}
	results, summary, err := client.Commands(ctx, path, items)
	result := Result{File: path, Results: results, Summary: summary, Commands: len(commands), Saved: err == nil && !readOnly}
	return result, err
}

// Create makes a new, empty document at file. The extension chooses its kind.
func Create(ctx context.Context, client *officecli.Client, file string) (string, error) {
	if !extensions[strings.ToLower(filepath.Ext(file))] {
		return "", fmt.Errorf("name a new .docx, .xlsx, or .pptx file")
	}
	path, err := filescope.Destination(ctx, file)
	if err != nil {
		return "", err
	}
	if path, err = filepath.Abs(path); err != nil {
		return "", err
	}
	if _, err := os.Lstat(path); !errors.Is(err, os.ErrNotExist) {
		return "", fmt.Errorf("%s already exists. Name a new file", filepath.Base(path))
	}
	if err := client.Create(ctx, path); err != nil {
		return "", err
	}
	return path, nil
}

var helpWord = regexp.MustCompile(`^[a-z][a-z0-9-]{0,40}$`)

// Help returns OfficeCLI's reference: its verbs, a format's element types, or
// one element type's properties and paths.
func Help(ctx context.Context, client *officecli.Client, format, element string) (string, error) {
	var topic []string
	switch format {
	case "":
		if element != "" {
			return "", fmt.Errorf("name the format (docx, xlsx, or pptx) for an element")
		}
	case "docx", "xlsx", "pptx":
		topic = append(topic, format)
	default:
		return "", fmt.Errorf("format must be docx, xlsx, or pptx")
	}
	if element != "" {
		if !helpWord.MatchString(element) {
			return "", fmt.Errorf("name an element type such as cell, paragraph, or shape")
		}
		topic = append(topic, element)
	}
	return client.Help(ctx, topic...)
}

func savedFile(ctx context.Context, file string) (string, error) {
	if file == "" {
		return "", fmt.Errorf("name the saved file")
	}
	if !extensions[strings.ToLower(filepath.Ext(file))] {
		return "", fmt.Errorf("commands work on .docx, .xlsx, and .pptx files")
	}
	path, err := filescope.Source(ctx, file)
	if err != nil {
		return "", err
	}
	if path, err = filepath.Abs(path); err != nil {
		return "", err
	}
	info, err := os.Stat(path)
	if err != nil {
		return "", err
	}
	if !info.Mode().IsRegular() {
		return "", fmt.Errorf("%s is not a regular file", filepath.Base(path))
	}
	return path, nil
}

// ownerFile reports the lock file Office keeps beside a file it has open:
// Excel and PowerPoint add "~$" to the name, and Word replaces its first two
// characters.
func ownerFile(path string) (string, bool) {
	dir, name := filepath.Dir(path), filepath.Base(path)
	owners := []string{"~$" + name}
	if runes := []rune(name); len(runes) > 2 {
		owners = append(owners, "~$"+string(runes[2:]))
	}
	for _, owner := range owners {
		if _, err := os.Lstat(filepath.Join(dir, owner)); !errors.Is(err, os.ErrNotExist) {
			return filepath.Join(dir, owner), true
		}
	}
	return "", false
}

// checkClosed refuses a write to the saved file while Office holds it open.
func checkClosed(path string) error {
	if _, open := ownerFile(path); open {
		return fmt.Errorf("%s is open in Office. Close it there before changing the saved file", filepath.Base(path))
	}
	return nil
}

func (c Command) validate() error {
	allowed, known := verbFields[c.Command]
	if !known {
		return fmt.Errorf("unknown command %q. Use get, query, view, set, add, remove, move, or swap", c.Command)
	}
	present := map[string]bool{
		"path": c.Path != "", "parent": c.Parent != "", "type": c.Type != "", "selector": c.Selector != "",
		"from": c.From != "", "to": c.To != "", "path2": c.Path2 != "", "index": c.Index != nil,
		"after": c.After != "", "before": c.Before != "", "mode": c.Mode != "", "depth": c.Depth != nil,
		"props": len(c.Props) != 0,
	}
	permitted := map[string]bool{}
	for _, field := range allowed {
		permitted[field] = true
	}
	for field, set := range present {
		if set && !permitted[field] {
			return fmt.Errorf("%s does not take %s", c.Command, field)
		}
	}
	for field, value := range map[string]string{"path": c.Path, "parent": c.Parent, "selector": c.Selector,
		"from": c.From, "to": c.To, "path2": c.Path2, "after": c.After, "before": c.Before, "type": c.Type} {
		if len(value) > MaxPathLength || strings.ContainsRune(value, 0) {
			return fmt.Errorf("%s is too long or contains a null character", field)
		}
	}
	positions := 0
	for _, set := range []bool{c.Index != nil, c.After != "", c.Before != ""} {
		if set {
			positions++
		}
	}
	if positions > 1 {
		return fmt.Errorf("give at most one of index, after, or before")
	}
	if c.Index != nil && *c.Index < 0 {
		return fmt.Errorf("index must be zero or more")
	}
	switch c.Command {
	case "get":
		if c.Depth != nil && (*c.Depth < 0 || *c.Depth > MaxDepth) {
			return fmt.Errorf("depth must be between 0 and %d", MaxDepth)
		}
	case "query":
		if c.Selector == "" {
			return fmt.Errorf("query needs a selector")
		}
	case "view":
		if !viewModes[c.Mode] {
			return fmt.Errorf("view mode must be text, annotated, outline, stats, or issues")
		}
	case "set":
		if c.Path == "" || len(c.Props) == 0 {
			return fmt.Errorf("set needs a path and at least one property")
		}
	case "add":
		if c.Parent == "" || (c.Type == "" && c.From == "") {
			return fmt.Errorf("add needs a parent and a type, or an element to copy from")
		}
	case "remove":
		if c.Path == "" {
			return fmt.Errorf("remove needs a path")
		}
	case "move":
		if c.Path == "" {
			return fmt.Errorf("move needs a path")
		}
	case "swap":
		if c.Path == "" || c.Path2 == "" {
			return fmt.Errorf("swap needs path and path2")
		}
	}
	if len(c.Props) > MaxProps {
		return fmt.Errorf("send at most %d properties", MaxProps)
	}
	seen := map[string]bool{}
	for _, prop := range c.Props {
		if !propName.MatchString(prop.Name) {
			return fmt.Errorf("property name %q is not valid", prop.Name)
		}
		key := strings.ToLower(prop.Name)
		if seen[key] {
			return fmt.Errorf("property %q is listed more than once", prop.Name)
		}
		seen[key] = true
		values := 0
		if prop.Text != nil {
			values++
			if len(*prop.Text) > MaxTextLength {
				return fmt.Errorf("property %q is longer than %d characters", prop.Name, MaxTextLength)
			}
		}
		if prop.Number != nil {
			values++
		}
		if prop.Boolean != nil {
			values++
		}
		if values != 1 {
			return fmt.Errorf("property %q needs exactly one of value, number, or boolean", prop.Name)
		}
	}
	return nil
}

// item converts a validated command to an OfficeCLI batch item and checks
// every file a property would load.
func (c Command) item(ctx context.Context) (map[string]any, error) {
	item := map[string]any{"command": c.Command}
	for field, value := range map[string]string{"path": c.Path, "parent": c.Parent, "type": c.Type,
		"selector": c.Selector, "from": c.From, "to": c.To, "path2": c.Path2, "after": c.After,
		"before": c.Before, "mode": c.Mode} {
		if value != "" {
			item[field] = value
		}
	}
	if c.Command == "get" && c.Path == "" {
		item["path"] = "/"
	}
	if c.Index != nil {
		item["index"] = *c.Index
	}
	if c.Depth != nil {
		item["depth"] = *c.Depth
	}
	if len(c.Props) != 0 {
		props := make(map[string]any, len(c.Props))
		for _, prop := range c.Props {
			value, err := prop.value(ctx)
			if err != nil {
				return nil, err
			}
			props[prop.Name] = value
		}
		item["props"] = props
	}
	return item, nil
}

func (p Prop) value(ctx context.Context) (any, error) {
	switch {
	case p.Number != nil:
		return *p.Number, nil
	case p.Boolean != nil:
		return *p.Boolean, nil
	}
	text := *p.Text
	key := strings.ToLower(p.Name)
	if !sourceProps[key] && !(maybeSourceProps[key] && namesFile(text)) {
		return text, nil
	}
	if strings.HasPrefix(strings.ToLower(text), "data:") {
		return text, nil
	}
	if urlScheme.MatchString(text) && !windowsDrive.MatchString(text) {
		return nil, fmt.Errorf("property %s loads files from saved files only, not from a URL", p.Name)
	}
	path, err := filescope.Source(ctx, text)
	if err != nil {
		return nil, fmt.Errorf("property %s: %w", p.Name, err)
	}
	if path, err = filepath.Abs(path); err != nil {
		return nil, err
	}
	info, err := os.Stat(path)
	if err != nil {
		return nil, fmt.Errorf("property %s: %w", p.Name, err)
	}
	if !info.Mode().IsRegular() {
		return nil, fmt.Errorf("property %s must name a regular file", p.Name)
	}
	return path, nil
}

// namesFile reports whether a value of an ambiguous property refers to a file
// rather than inline data or an enumerated value.
func namesFile(value string) bool {
	if urlScheme.MatchString(value) || windowsDrive.MatchString(value) ||
		strings.HasPrefix(value, "/") || strings.HasPrefix(value, "~") ||
		strings.HasPrefix(value, "./") || strings.HasPrefix(value, "../") ||
		strings.HasPrefix(value, `.\`) || strings.HasPrefix(value, `..\`) {
		return true
	}
	if strings.ContainsAny(value, ",;\n") {
		return false
	}
	info, err := os.Stat(value)
	return err == nil && info.Mode().IsRegular()
}

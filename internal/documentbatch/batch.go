// Package documentbatch defines a batch against one saved or open Office document.
package documentbatch

import (
	"encoding/json"
	"fmt"
	"path/filepath"
	"regexp"
	"strings"
	"unicode/utf16"

	"github.com/xuri/excelize/v2"
)

const (
	MaxCommands = 500
	MaxBytes    = 512 << 10
	MaxCells    = 2000

	Verified    = "verified"
	RolledBack  = "rolled_back"
	Unconfirmed = "unconfirmed"
	Failed      = "failed"
)

type Request struct {
	File     string    `json:"file" jsonschema:"Full path to a saved Office file, or the path or alias of a connected workbook for the live backend"`
	Backend  string    `json:"backend,omitempty" jsonschema:"saved (default) or live for an open Excel workbook"`
	RunID    string    `json:"run_id,omitempty" jsonschema:"Unique ID used to recover the outcome after a disconnect"`
	Commands []Command `json:"commands" jsonschema:"Ordered commands for one document. Live supports get and set of cell values"`
}

type Command struct {
	Command  string     `json:"command"`
	Path     string     `json:"path,omitempty"`
	Parent   string     `json:"parent,omitempty"`
	Type     string     `json:"type,omitempty"`
	Selector string     `json:"selector,omitempty"`
	From     string     `json:"from,omitempty"`
	To       string     `json:"to,omitempty"`
	Path2    string     `json:"path2,omitempty"`
	After    string     `json:"after,omitempty"`
	Before   string     `json:"before,omitempty"`
	Index    *int       `json:"index,omitempty"`
	Depth    *int       `json:"depth,omitempty"`
	Mode     string     `json:"mode,omitempty"`
	Props    []Property `json:"props,omitempty"`
}

type Property struct {
	Name    string   `json:"name"`
	Value   *string  `json:"value,omitempty"`
	Number  *float64 `json:"number,omitempty"`
	Boolean *bool    `json:"boolean,omitempty"`
}

type Outcome struct {
	Status     string            `json:"status"`
	FailedStep int               `json:"failed_step,omitempty"`
	Message    string            `json:"message,omitempty"`
	Results    []json.RawMessage `json:"results,omitempty"`
}

var runName = regexp.MustCompile(`^[A-Za-z0-9][A-Za-z0-9_-]{0,63}$`)

func (request *Request) Validate() error {
	if request.Backend == "" {
		request.Backend = "saved"
	}
	if request.Backend != "saved" && request.Backend != "live" {
		return fmt.Errorf("choose the saved or live batch backend")
	}
	if request.File == "" || len(request.File) > 4096 {
		return fmt.Errorf("choose one Office document")
	}
	if request.Backend == "saved" {
		switch strings.ToLower(filepath.Ext(request.File)) {
		case ".xlsx", ".docx", ".pptx":
		default:
			return fmt.Errorf("choose a saved XLSX, DOCX, or PPTX file")
		}
		if !filepath.IsAbs(request.File) {
			return fmt.Errorf("use the full path of the saved Office file")
		}
	}
	if request.RunID != "" && !runName.MatchString(request.RunID) {
		return fmt.Errorf("choose a run ID with up to 64 letters, digits, hyphens, or underscores")
	}
	if len(request.Commands) == 0 || len(request.Commands) > MaxCommands {
		return fmt.Errorf("a document batch requires 1 to %d commands", MaxCommands)
	}
	if body, err := json.Marshal(request); err != nil || len(body) > MaxBytes {
		return fmt.Errorf("the document batch exceeds %d bytes or contains invalid values", MaxBytes)
	}
	cells := 0
	for i, cmd := range request.Commands {
		if _, err := cmd.officeCommand(); err != nil {
			return fmt.Errorf("batch command %d: %w", i+1, err)
		}
		if request.Backend == "live" {
			size, err := cmd.liveCells()
			if err != nil {
				return fmt.Errorf("batch command %d: %w", i+1, err)
			}
			cells += size
			if cells > MaxCells {
				return fmt.Errorf("live batches may address at most %d cells in total", MaxCells)
			}
		}
	}
	return nil
}

func (request Request) Writes() bool {
	for _, cmd := range request.Commands {
		switch cmd.Command {
		case "set", "add", "remove", "move", "swap":
			return true
		}
	}
	return false
}

func (cmd Command) liveCells() (int, error) {
	if cmd.Command != "get" && cmd.Command != "set" {
		return 0, fmt.Errorf("live Excel batches support get and set")
	}
	if cmd.Depth != nil || cmd.Selector != "" {
		return 0, fmt.Errorf("live Excel reads use a worksheet and range path")
	}
	if cmd.Command == "set" && (len(cmd.Props) != 1 || cmd.Props[0].Name != "value") {
		return 0, fmt.Errorf("live Excel set supports the value property")
	}
	if cmd.Command == "set" && cmd.Props[0].Value != nil {
		length := 0
		for _, character := range *cmd.Props[0].Value {
			length += utf16.RuneLen(character)
		}
		if length > 32767 {
			return 0, fmt.Errorf("the live Excel value exceeds the cell text limit")
		}
	}
	sheet, address, ok := strings.Cut(strings.TrimPrefix(cmd.Path, "/"), "/")
	if !strings.HasPrefix(cmd.Path, "/") || !ok || sheet == "" || address == "" {
		return 0, fmt.Errorf("use a cell or rectangular range such as /Sheet1/A1:B4")
	}
	first, last, hasRange := strings.Cut(address, ":")
	if !hasRange {
		last = first
	}
	col, row, fromErr := excelize.CellNameToCoordinates(first)
	endCol, endRow, toErr := excelize.CellNameToCoordinates(last)
	if fromErr != nil || toErr != nil || endCol < col || endRow < row ||
		endCol > 16384 || endRow > 1048576 {
		return 0, fmt.Errorf("use a valid Excel cell or rectangular range")
	}
	return (endCol - col + 1) * (endRow - row + 1), nil
}

func (cmd Command) officeCommand() (map[string]any, error) {
	// Every forwarded field belongs to the current document. In particular,
	// sources and properties that import another file stay outside this tool.
	raw := map[string]any{"command": cmd.Command}
	if cmd.From != "" {
		return nil, fmt.Errorf("batch commands cannot import a source file")
	}
	if cmd.Parent != "" && cmd.Command != "add" || cmd.Type != "" && cmd.Command != "add" ||
		cmd.Selector != "" && cmd.Command != "query" || cmd.To != "" && cmd.Command != "move" ||
		cmd.Path2 != "" && cmd.Command != "swap" || cmd.Depth != nil && cmd.Command != "get" ||
		cmd.Mode != "" && cmd.Command != "view" ||
		(cmd.Index != nil || cmd.After != "" || cmd.Before != "") && cmd.Command != "add" && cmd.Command != "move" {
		return nil, fmt.Errorf("the command has fields that do not apply to %s", cmd.Command)
	}
	if cmd.Index != nil && *cmd.Index < 0 || cmd.Depth != nil && (*cmd.Depth < 0 || *cmd.Depth > 8) {
		return nil, fmt.Errorf("invalid command index or depth")
	}
	switch cmd.Command {
	case "get":
		raw["path"] = cmd.Path
		if cmd.Depth != nil {
			raw["depth"] = *cmd.Depth
		}
	case "query":
		if cmd.Selector == "" {
			return nil, fmt.Errorf("query needs a selector")
		}
		raw["selector"] = cmd.Selector
	case "view":
		switch cmd.Mode {
		case "", "text", "annotated", "outline", "stats", "issues":
			raw["mode"] = cmd.Mode
		default:
			return nil, fmt.Errorf("unsupported view mode %q", cmd.Mode)
		}
	case "set", "remove", "move", "swap":
		if cmd.Path == "" {
			return nil, fmt.Errorf("%s needs an element path", cmd.Command)
		}
		raw["path"] = cmd.Path
		if cmd.Command == "swap" {
			if cmd.Path2 == "" {
				return nil, fmt.Errorf("swap needs a second element path")
			}
			raw["path2"] = cmd.Path2
		}
		if cmd.Command == "move" {
			if cmd.To != "" {
				raw["to"] = cmd.To
			}
			cmd.position(raw)
		}
	case "add":
		if cmd.Parent == "" || cmd.Type == "" {
			return nil, fmt.Errorf("add needs a parent path and element type")
		}
		switch strings.ToLower(cmd.Type) {
		case "sheet", "table", "row", "column", "paragraph", "run", "slide", "shape", "textbox":
		default:
			return nil, fmt.Errorf("unsupported file-local add type %q", cmd.Type)
		}
		raw["parent"], raw["type"] = cmd.Parent, cmd.Type
		cmd.position(raw)
	default:
		return nil, fmt.Errorf("unsupported batch command %q", cmd.Command)
	}
	if len(cmd.Props) > 200 || cmd.Command == "set" && len(cmd.Props) == 0 {
		return nil, fmt.Errorf("choose 1 to 200 properties for set and up to 200 for add")
	}
	if len(cmd.Props) > 0 {
		if cmd.Command != "set" && cmd.Command != "add" {
			return nil, fmt.Errorf("%s does not accept properties", cmd.Command)
		}
		props := make(map[string]any, len(cmd.Props))
		for _, prop := range cmd.Props {
			name := strings.ToLower(prop.Name)
			if _, exists := props[name]; exists {
				return nil, fmt.Errorf("property %q is repeated", prop.Name)
			}
			value, err := prop.literal()
			if err != nil {
				return nil, err
			}
			props[name] = value
		}
		raw["props"] = props
	}
	return raw, nil
}

func (cmd Command) position(raw map[string]any) {
	if cmd.Index != nil {
		raw["index"] = *cmd.Index
	}
	if cmd.After != "" {
		raw["after"] = cmd.After
	}
	if cmd.Before != "" {
		raw["before"] = cmd.Before
	}
}

func (prop Property) literal() (any, error) {
	switch strings.ToLower(prop.Name) {
	case "value", "formula", "text", "name", "title", "style", "caption", "range",
		"bold", "italic", "underline", "font", "fontsize", "color", "numberformat",
		"width", "height", "x", "y":
	default:
		return nil, fmt.Errorf("unsupported document batch property %q", prop.Name)
	}
	values := []any{}
	if prop.Value != nil {
		if len(*prop.Value) > 100000 {
			return nil, fmt.Errorf("property %q exceeds the text limit", prop.Name)
		}
		values = append(values, *prop.Value)
	}
	if prop.Number != nil {
		values = append(values, *prop.Number)
	}
	if prop.Boolean != nil {
		values = append(values, *prop.Boolean)
	}
	if len(values) != 1 {
		return nil, fmt.Errorf("property %q needs exactly one supported value, number, or boolean", prop.Name)
	}
	return values[0], nil
}

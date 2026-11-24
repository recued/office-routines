package pipeline

import (
	"encoding/json"
	"fmt"
	"strconv"
	"strings"
	"time"

	"github.com/xuri/excelize/v2"

	"officerelay/internal/data"
)

type Spec struct {
	Version int               `json:"version"`
	Kind    string            `json:"kind"`
	Output  string            `json:"output"`
	Storage Storage           `json:"storage,omitempty"`
	Sources []Source          `json:"sources"`
	Steps   []json.RawMessage `json:"steps,omitempty"`
	Outputs []Output          `json:"outputs"`
}

type Column struct {
	Name     string `json:"name"`
	Type     string `json:"type"`
	Scale    int    `json:"scale,omitempty"`
	Nullable bool   `json:"nullable,omitempty"`
}

type Source struct {
	Name       string     `json:"name"`
	Columns    []Column   `json:"columns"`
	Files      []Input    `json:"files"`
	Provenance Provenance `json:"provenance,omitzero"`
}

type Input struct {
	Path       string            `json:"path,omitempty"`
	Glob       string            `json:"glob,omitempty"`
	Sheet      string            `json:"sheet,omitempty"`
	Table      string            `json:"table,omitempty"`
	Workbook   string            `json:"workbook,omitempty"`
	DateSystem string            `json:"date_system,omitempty"`
	Columns    map[string]string `json:"columns,omitempty"`
}

type Output struct {
	Table   string          `json:"table"`
	File    string          `json:"file,omitempty"`
	SplitBy []string        `json:"split_by,omitempty"`
	Folder  string          `json:"folder,omitempty"`
	Format  string          `json:"format,omitempty"`
	Live    *LiveTarget     `json:"live,omitempty"`
	Update  *WorkbookTarget `json:"update,omitempty"`
}

type WorkbookTarget struct {
	Path    string            `json:"path"`
	Sheet   string            `json:"sheet,omitempty"`
	Table   string            `json:"table"`
	Keys    []string          `json:"keys"`
	Columns map[string]string `json:"columns,omitempty"`
}

type LiveTarget struct {
	Workbook string            `json:"workbook"`
	Table    string            `json:"table"`
	Keys     []string          `json:"keys"`
	Columns  map[string]string `json:"columns,omitempty"`
}

func (spec Spec) HasLiveOutput() bool {
	for _, output := range spec.Outputs {
		if output.Live != nil {
			return true
		}
	}
	return false
}

type Result struct {
	OfficeCLICalls   int             `json:"-"`
	Rows             int             `json:"rows"`
	Files            int             `json:"files"`
	SourceReads      int             `json:"source_reads"`
	Storage          string          `json:"storage"`
	DiskBytes        int64           `json:"staging_bytes"`
	SnapshotBytes    int64           `json:"live_snapshot_bytes,omitempty"`
	ScratchPeakBytes int64           `json:"scratch_peak_bytes"`
	SQLiteLimitBytes int64           `json:"sqlite_memory_limit_bytes"`
	Live             *data.LiveWrite `json:"live,omitempty"`
}

const excelIntegerLimit = 999_999_999_999_999

func checkColumns(columns []Column) error {
	if len(columns) == 0 {
		return fmt.Errorf("a table requires at least one column")
	}
	seen := make(map[string]bool)
	for _, col := range columns {
		key := strings.ToLower(col.Name)
		if strings.TrimSpace(key) == "" || seen[key] {
			return fmt.Errorf("empty or duplicate column name %q", col.Name)
		}
		seen[key] = true
		switch col.Type {
		case "text", "integer", "date", "boolean":
			if col.Scale != 0 {
				return fmt.Errorf("scale is only supported for decimal column %q", col.Name)
			}
		case "decimal":
			if col.Scale < 0 || col.Scale > 18 {
				return fmt.Errorf("decimal scale for %q is outside 0 to 18", col.Name)
			}
		default:
			return fmt.Errorf("column %q has unknown type %q", col.Name, col.Type)
		}
	}
	return nil
}

func (col Column) sqlType() string {
	switch col.Type {
	case "integer", "decimal", "boolean":
		return "INTEGER"
	default:
		return "TEXT"
	}
}

func (col Column) parse(value string, format data.Format) (any, error) {
	if col.Nullable && value == "" {
		return nil, nil
	}
	if col.Type == "text" {
		return value, nil
	}
	value = strings.TrimSpace(value)
	switch col.Type {
	case "integer":
		if parsed, err := scaledInteger(value, 0); err == nil {
			return parsed, nil
		}
	case "decimal":
		if parsed, err := scaledInteger(value, col.Scale); err == nil {
			return parsed, nil
		}
	case "boolean":
		if parsed, err := strconv.ParseBool(value); err == nil {
			if parsed {
				return int64(1), nil
			}
			return int64(0), nil
		}
	case "date":
		if day, err := time.Parse(time.DateOnly, value); err == nil {
			return day.Format(time.DateOnly), nil
		}
		if format.Workbook {
			serial, err := scaledInteger(value, 0)
			if err == nil && serial >= 0 && serial <= 2_958_465 && (format.Date1904 || serial != 60) {
				if day, err := excelize.ExcelDateToTime(float64(serial), format.Date1904); err == nil &&
					day.Year() <= 9999 {
					return day.Format(time.DateOnly), nil
				}
			}
		}
	}
	return nil, fmt.Errorf("value for %q is outside its declared %s type", col.Name, col.Type)
}

func scaledInteger(text string, scale int) (int64, error) {
	sign := ""
	if strings.HasPrefix(text, "-") || strings.HasPrefix(text, "+") {
		sign, text = text[:1], text[1:]
	}
	exponent := int64(0)
	if i := strings.IndexAny(text, "eE"); i >= 0 {
		var err error
		exponent, err = strconv.ParseInt(text[i+1:], 10, 32)
		if err != nil {
			return 0, fmt.Errorf("invalid decimal exponent")
		}
		text = text[:i]
	}
	whole, fractional, _ := strings.Cut(text, ".")
	if len(whole)+len(fractional) == 0 {
		return 0, fmt.Errorf("decimal needs digits")
	}
	for _, digits := range []string{whole, fractional} {
		for _, char := range digits {
			if char < '0' || char > '9' {
				return 0, fmt.Errorf("invalid decimal digit")
			}
		}
	}
	digits := strings.TrimLeft(whole+fractional, "0")
	if digits == "" {
		return 0, nil
	}
	shift := exponent + int64(scale) - int64(len(fractional))
	if shift < 0 {
		cut := int64(len(digits)) + shift
		if cut <= 0 || strings.Trim(digits[cut:], "0") != "" {
			return 0, fmt.Errorf("decimal has more than %d places", scale)
		}
		digits = digits[:cut]
	} else {
		if int64(len(digits))+shift > 19 {
			return 0, fmt.Errorf("decimal exceeds the exact 64-bit range")
		}
		digits += strings.Repeat("0", int(shift))
	}
	return strconv.ParseInt(sign+digits, 10, 64)
}

func (col Column) text(value any) string {
	if value == nil {
		return ""
	}
	if text, ok := value.(string); ok {
		return text
	}
	number := value.(int64)
	switch col.Type {
	case "boolean":
		return strconv.FormatBool(number != 0)
	case "decimal":
		return decimalText(number, col.Scale)
	default:
		return strconv.FormatInt(number, 10)
	}
}

func decimalText(number int64, scale int) string {
	result := strconv.FormatInt(number, 10)
	if scale == 0 {
		return result
	}
	digits, negative := strings.CutPrefix(result, "-")
	if len(digits) <= scale {
		digits = strings.Repeat("0", scale-len(digits)+1) + digits
	}
	point := len(digits) - scale
	result = digits[:point] + "." + digits[point:]
	if negative {
		result = "-" + result
	}
	return result
}

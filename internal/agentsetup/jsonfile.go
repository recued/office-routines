package agentsetup

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"io/fs"
	"os"
	"path/filepath"
	"slices"
)

// shape is how an app writes a server entry.
type shape int

const (
	// {"command": "...", "args": [...], "env": {...}}
	commandShape shape = iota
	// Claude Code: commandShape with "type": "stdio".
	stdioShape
	// OpenCode: {"type": "local", "command": [...], "environment": {...}}
	openCodeShape
)

// A fileStore is an app's JSON file, with its servers in the object at key.
type fileStore struct {
	path  string
	key   string
	shape shape
	// fresh holds the members a new file starts with, before key.
	fresh []member
}

func (f fileStore) where() string { return f.path }

func (f fileStore) read(context.Context) (*entry, error) {
	return readEntry(f.path, f.key, f.shape)
}

func (f fileStore) update(_ context.Context, decide func(*entry) (*Server, error)) (bool, error) {
	changed, err := changeEntry(f.path, f.key, f.shape, f.fresh, decide)
	var unreadable leftAlone
	if errors.As(err, &unreadable) {
		// Say what to add by hand, since the file cannot be edited exactly.
		if next, decideErr := decide(nil); decideErr == nil && next != nil {
			value, _ := marshal(map[string]json.RawMessage{Name: encodeEntry(*next, f.shape)})
			err = fmt.Errorf("%w. To add OfficeRoutines yourself, put this in the %q object: %s", err, f.key, value)
		}
	}
	return changed, err
}

// leftAlone means a file was not changed because it could not be read exactly.
type leftAlone struct{ reason string }

func (e leftAlone) Error() string { return e.reason }

// A member is one name and its JSON value, in the order the file has them.
type member struct {
	key   string
	value json.RawMessage
}

var byteOrderMark = []byte("\xef\xbb\xbf")

// parseObject reads a strict JSON object, keeping its members in order. An
// empty document reads as an empty object.
func parseObject(data []byte) ([]member, error) {
	data = bytes.TrimPrefix(data, byteOrderMark)
	if len(bytes.TrimSpace(data)) == 0 {
		return nil, nil
	}
	decoder := json.NewDecoder(bytes.NewReader(data))
	if token, err := decoder.Token(); err != nil {
		return nil, err
	} else if token != json.Delim('{') {
		return nil, errors.New("it does not hold a JSON object")
	}
	var members []member
	for decoder.More() {
		token, err := decoder.Token()
		if err != nil {
			return nil, err
		}
		key, ok := token.(string)
		if !ok {
			return nil, errors.New("it does not hold a JSON object")
		}
		var value json.RawMessage
		if err := decoder.Decode(&value); err != nil {
			return nil, err
		}
		members = append(members, member{key: key, value: value})
	}
	if _, err := decoder.Token(); err != nil {
		return nil, err
	}
	if _, err := decoder.Token(); err != io.EOF {
		if err == nil {
			err = errors.New("it has more after its JSON object")
		}
		return nil, err
	}
	return members, nil
}

func indexes(members []member, key string) []int {
	var found []int
	for i, m := range members {
		if m.key == key {
			found = append(found, i)
		}
	}
	return found
}

// readConfig reads the JSON object in path. A missing file reads as nil.
func readConfig(path string) ([]byte, []member, error) {
	data, err := os.ReadFile(path)
	if errors.Is(err, fs.ErrNotExist) {
		return nil, nil, nil
	}
	if err != nil {
		return nil, nil, err
	}
	members, err := parseObject(data)
	if err != nil {
		return nil, nil, leftAlone{fmt.Sprintf("%s is not plain JSON, so OfficeRoutines left it alone (%v)", path, err)}
	}
	return data, members, nil
}

// servers finds the object at key: its index in members, or -1, and its own
// members.
func servers(path, key string, members []member) (int, []member, error) {
	at := indexes(members, key)
	switch len(at) {
	case 0:
		return -1, nil, nil
	case 1:
		entries, err := parseObject(members[at[0]].value)
		if err != nil {
			return 0, nil, leftAlone{fmt.Sprintf("%q in %s is not a JSON object, so OfficeRoutines left the file alone", key, path)}
		}
		return at[0], entries, nil
	}
	return 0, nil, leftAlone{fmt.Sprintf("%s names %q more than once, so OfficeRoutines left it alone", path, key)}
}

func readEntry(path, key string, shape shape) (*entry, error) {
	_, members, err := readConfig(path)
	if err != nil {
		return nil, err
	}
	_, entries, err := servers(path, key, members)
	if err != nil {
		return nil, err
	}
	if mine := indexes(entries, Name); len(mine) > 0 {
		return decodeEntry(entries[mine[len(mine)-1]].value, shape), nil
	}
	return nil, nil
}

// changeEntry applies decide to the entry named Name in the object at key
// and writes the file when the entry changes. Every other member keeps its
// value and place.
func changeEntry(path, key string, shape shape, fresh []member, decide func(*entry) (*Server, error)) (bool, error) {
	data, members, err := readConfig(path)
	if err != nil {
		return false, err
	}
	at, entries, err := servers(path, key, members)
	if err != nil {
		return false, err
	}
	mine := indexes(entries, Name)
	var current *entry
	if len(mine) > 0 {
		current = decodeEntry(entries[mine[len(mine)-1]].value, shape)
	}
	next, err := decide(current)
	if err != nil {
		return false, err
	}
	var value json.RawMessage
	switch {
	case next == nil && len(mine) == 0:
		return false, nil
	case next != nil && len(mine) == 1 && current.foreign == "" && current.server.same(*next):
		return false, nil
	case next != nil:
		value = encodeEntry(*next, shape)
	}
	// Put the entry where the first one was, and drop any repeats.
	var updated []member
	for _, e := range entries {
		if e.key != Name {
			updated = append(updated, e)
		} else if value != nil {
			updated = append(updated, member{key: Name, value: value})
			value = nil
		}
	}
	if value != nil {
		updated = append(updated, member{key: Name, value: value})
	}
	object, err := compactObject(updated)
	if err != nil {
		return false, err
	}
	if at >= 0 {
		members[at].value = object
	} else {
		if data == nil {
			members = slices.Clone(fresh)
		}
		members = append(members, member{key: key, value: object})
	}
	out, err := encodeFile(members, data)
	if err != nil {
		return false, err
	}
	if err := sameMembers(out, members); err != nil {
		return false, fmt.Errorf("OfficeRoutines did not change %s: %w", path, err)
	}
	return true, replaceFile(path, data, out)
}

// compactObject writes members as one compact JSON object.
func compactObject(members []member) ([]byte, error) {
	var compact bytes.Buffer
	compact.WriteByte('{')
	for i, m := range members {
		if i > 0 {
			compact.WriteByte(',')
		}
		key, err := marshal(m.key)
		if err != nil {
			return nil, err
		}
		compact.Write(key)
		compact.WriteByte(':')
		if err := json.Compact(&compact, m.value); err != nil {
			return nil, err
		}
	}
	compact.WriteByte('}')
	return compact.Bytes(), nil
}

// encodeFile writes members as a JSON file, keeping the original file's
// indentation, line endings, and byte order mark.
func encodeFile(members []member, original []byte) ([]byte, error) {
	compact, err := compactObject(members)
	if err != nil {
		return nil, err
	}
	var out bytes.Buffer
	if bytes.HasPrefix(original, byteOrderMark) {
		out.Write(byteOrderMark)
	}
	if err := json.Indent(&out, compact, "", indentOf(original)); err != nil {
		return nil, err
	}
	out.WriteByte('\n')
	if bytes.Contains(original, []byte("\r\n")) {
		return bytes.ReplaceAll(out.Bytes(), []byte("\n"), []byte("\r\n")), nil
	}
	return out.Bytes(), nil
}

// indentOf returns one level of the file's indentation: that of its first
// indented line, which holds a top-level member.
func indentOf(data []byte) string {
	lines := bytes.Split(data, []byte("\n"))
	for _, line := range lines[min(1, len(lines)):] {
		content := bytes.TrimLeft(line, " \t")
		if len(content) != len(line) && len(bytes.TrimSpace(content)) != 0 {
			return string(line[:len(line)-len(content)])
		}
	}
	return "  "
}

// sameMembers checks that out reads back as members, value for value.
func sameMembers(out []byte, members []member) error {
	written, err := parseObject(out)
	if err != nil {
		return err
	}
	if len(written) != len(members) {
		return errors.New("the new file did not read back as intended")
	}
	for i := range members {
		var a, b bytes.Buffer
		if json.Compact(&a, written[i].value) != nil || json.Compact(&b, members[i].value) != nil ||
			written[i].key != members[i].key || !bytes.Equal(a.Bytes(), b.Bytes()) {
			return errors.New("the new file did not read back as intended")
		}
	}
	return nil
}

// replaceFile writes data over path through a temporary file, unless the
// file no longer holds original. A linked file stays linked.
func replaceFile(path string, original, data []byte) error {
	target := path
	if resolved, err := filepath.EvalSymlinks(path); err == nil {
		target = resolved
	}
	mode := os.FileMode(0o600)
	if info, err := os.Stat(target); err == nil {
		mode = info.Mode().Perm()
	}
	now, err := os.ReadFile(target)
	if err != nil && !errors.Is(err, fs.ErrNotExist) {
		return err
	}
	if !bytes.Equal(now, original) {
		return fmt.Errorf("%s changed while OfficeRoutines was editing it, so it was left as it is now. Run the command again", path)
	}
	temp, err := os.CreateTemp(filepath.Dir(target), "."+filepath.Base(target)+".officeroutines-*")
	if err != nil {
		return err
	}
	defer os.Remove(temp.Name())
	_, err = temp.Write(data)
	if err == nil {
		err = temp.Chmod(mode)
	}
	if err == nil {
		err = temp.Sync()
	}
	if closeErr := temp.Close(); err == nil {
		err = closeErr
	}
	if err != nil {
		return err
	}
	return os.Rename(temp.Name(), target)
}

func marshal(value any) ([]byte, error) {
	var out bytes.Buffer
	encoder := json.NewEncoder(&out)
	encoder.SetEscapeHTML(false)
	if err := encoder.Encode(value); err != nil {
		return nil, err
	}
	return bytes.TrimRight(out.Bytes(), "\n"), nil
}

func encodeEntry(server Server, shape shape) json.RawMessage {
	var value any
	switch shape {
	case openCodeShape:
		value = struct {
			Type        string            `json:"type"`
			Command     []string          `json:"command"`
			Environment map[string]string `json:"environment,omitempty"`
		}{"local", append([]string{server.Command}, server.Args...), server.Env}
	case stdioShape:
		value = struct {
			Type    string            `json:"type"`
			Command string            `json:"command"`
			Args    []string          `json:"args"`
			Env     map[string]string `json:"env,omitempty"`
		}{"stdio", server.Command, server.Args, server.Env}
	default:
		value = server
	}
	data, err := marshal(value)
	if err != nil {
		panic(err) // strings only
	}
	return data
}

func decodeEntry(raw json.RawMessage, shape shape) *entry {
	var fields struct {
		Type        string            `json:"type"`
		Command     json.RawMessage   `json:"command"`
		Args        []string          `json:"args"`
		Env         map[string]string `json:"env"`
		Environment map[string]string `json:"environment"`
		URL         string            `json:"url"`
	}
	if err := json.Unmarshal(raw, &fields); err != nil {
		return &entry{foreign: "an entry OfficeRoutines cannot read"}
	}
	if fields.URL != "" {
		return &entry{foreign: "a server at " + fields.URL}
	}
	var server Server
	if shape == openCodeShape {
		var command []string
		if json.Unmarshal(fields.Command, &command) == nil && len(command) > 0 && (fields.Type == "" || fields.Type == "local") {
			server = Server{Command: command[0], Args: command[1:], Env: fields.Environment}
		}
	} else {
		var command string
		if json.Unmarshal(fields.Command, &command) == nil && (fields.Type == "" || fields.Type == "stdio") {
			server = Server{Command: command, Args: fields.Args, Env: fields.Env}
		}
	}
	if !server.local() {
		return &entry{foreign: describe(server)}
	}
	return &entry{server: server}
}

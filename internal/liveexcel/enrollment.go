package liveexcel

import (
	"crypto/rand"
	"encoding/hex"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"net/url"
	"os"
	"path/filepath"
	"runtime"
	"strings"

	"officeroutines/internal/appconfig"
	"officeroutines/internal/publish"
)

type workbookEnrollment struct {
	token   string
	path    string
	aliases map[string]string
	byPath  map[string]string
}

func loadWorkbookEnrollment(options ServeOptions) (*workbookEnrollment, error) {
	var selections map[string]string
	if config := options.Workbooks; config != "" {
		content, err := os.ReadFile(config)
		if err != nil {
			return nil, err
		}
		if err := json.Unmarshal(content, &selections); err != nil {
			return nil, fmt.Errorf("read workbook aliases: %w", err)
		}
	}
	enrollment := &workbookEnrollment{aliases: make(map[string]string), byPath: make(map[string]string)}
	for alias, path := range selections {
		if !workbookAlias.MatchString(alias) || strings.TrimSpace(path) == "" {
			return nil, fmt.Errorf("workbook aliases need valid names and saved file paths")
		}
		if !filepath.IsAbs(path) {
			path = filepath.Join(filepath.Dir(options.Workbooks), path)
		}
		path, err := filepath.Abs(path)
		if err != nil {
			return nil, err
		}
		key := documentPath(path)
		if key == "" {
			return nil, fmt.Errorf("workbook alias %q must name a local file path", alias)
		}
		if _, duplicate := enrollment.byPath[key]; duplicate {
			return nil, fmt.Errorf("each workbook file must have a single configured alias")
		}
		enrollment.aliases[alias], enrollment.byPath[key] = key, alias
	}
	state, err := enrollmentPath(options)
	if err != nil {
		return nil, err
	}
	enrollment.token, err = loadEnrollment(state, options.ConnectionFile+".enrollment")
	if err != nil {
		return nil, fmt.Errorf("Excel enrollment state: %w", err)
	}
	enrollment.path = state
	return enrollment, nil
}

func enrollmentPath(options ServeOptions) (string, error) {
	if options.EnrollmentFile != "" {
		return options.EnrollmentFile, nil
	}
	if options.Port == 0 {
		return options.ConnectionFile + ".enrollment", nil
	}
	path, err := appconfig.UserPath(fmt.Sprintf("excel-%d.enrollment", options.Port))
	if err != nil {
		return "", err
	}
	if err := os.MkdirAll(filepath.Dir(path), 0o700); err != nil {
		return "", err
	}
	return path, nil
}

func documentPath(location string) string {
	if !filepath.IsAbs(location) {
		parsed, err := url.Parse(location)
		if err != nil || parsed.Scheme != "file" || (parsed.Host != "" && !strings.EqualFold(parsed.Host, "localhost")) ||
			parsed.User != nil || parsed.RawQuery != "" || parsed.Fragment != "" {
			return ""
		}
		location = filepath.FromSlash(parsed.Path)
		if runtime.GOOS == "windows" && len(location) > 2 && location[0] == '\\' && location[2] == ':' {
			location = location[1:]
		}
	}
	if !filepath.IsAbs(location) || (runtime.GOOS == "windows" && strings.HasPrefix(filepath.VolumeName(location), `\\`)) {
		return ""
	}
	resolved, err := filepath.EvalSymlinks(location)
	if err != nil {
		// A live Excel workbook can be accessible to Excel even when the
		// companion cannot read its directory.
		return filepath.Clean(location)
	}
	return resolved
}

func loadEnrollment(path, legacy string) (string, error) {
	token, err := readEnrollment(path)
	if !errors.Is(err, os.ErrNotExist) {
		return token, err
	}
	if legacy != path {
		token, err = readEnrollment(legacy)
		if err != nil && !errors.Is(err, os.ErrNotExist) {
			return "", err
		}
	}
	if token == "" {
		token = newEnrollmentToken()
	}
	if err := writeEnrollment(path, token, false); err != nil {
		if errors.Is(err, os.ErrExist) {
			return readEnrollment(path)
		}
		return "", err
	}
	return token, nil
}

func newEnrollmentToken() string {
	var secret [32]byte
	rand.Read(secret[:])
	return hex.EncodeToString(secret[:])
}

func writeEnrollment(path, token string, replace bool) error {
	staged, err := appconfig.CreatePrivateTemp(filepath.Dir(path), ".ofrt-enrollment-")
	if err != nil {
		return err
	}
	defer os.Remove(staged.Name())
	_, err = io.WriteString(staged, token)
	if err == nil {
		err = staged.Sync()
	}
	if err := errors.Join(err, staged.Close()); err != nil {
		return err
	}
	if replace {
		return os.Rename(staged.Name(), path)
	}
	return publish.MoveNew(staged.Name(), path)
}

func readEnrollment(path string) (string, error) {
	content, _, err := appconfig.ReadPrivateFile(path, 64)
	if err != nil {
		return "", err
	}
	if data, err := hex.DecodeString(string(content)); err != nil || len(data) != 32 {
		return "", fmt.Errorf("invalid enrollment file")
	}
	return string(content), nil
}

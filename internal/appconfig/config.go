package appconfig

import (
	"errors"
	"os"
	"path/filepath"
)

// Env reads an ofrt setting and accepts the corresponding OfficeRelay setting
// from existing service and MCP configurations.
func Env(name string) string {
	if value, ok := os.LookupEnv("OFRT_" + name); ok {
		return value
	}
	return os.Getenv("OFFICERELAY_" + name)
}

// UserPath uses the existing profile when upgrading so the companion and CLI
// keep sharing recipes and pane enrollment.
func UserPath(name string) (string, error) {
	config, err := os.UserConfigDir()
	if err != nil {
		return "", err
	}
	return userPath(config, name)
}

func userPath(config, name string) (string, error) {
	legacy := filepath.Join(config, "OfficeRelay")
	if _, err := os.Lstat(legacy); err == nil {
		return filepath.Join(legacy, name), nil
	} else if !errors.Is(err, os.ErrNotExist) {
		return "", err
	}
	return filepath.Join(config, "OfficeRoutines", name), nil
}

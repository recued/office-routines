package appconfig

import (
	"fmt"
	"io"
	"os"
)

// ReadPrivateFile reads a bounded, regular file with private permissions.
func ReadPrivateFile(path string, limit int64) ([]byte, os.FileInfo, error) {
	info, err := os.Lstat(path)
	if err != nil {
		return nil, nil, err
	}
	if !info.Mode().IsRegular() {
		return nil, nil, fmt.Errorf("%q must be a private regular file", path)
	}
	file, err := os.Open(path)
	if err != nil {
		return nil, nil, err
	}
	defer file.Close()
	current, err := file.Stat()
	if err != nil {
		return nil, nil, err
	}
	if !os.SameFile(info, current) {
		return nil, nil, fmt.Errorf("%q changed while opening it", path)
	}
	if err := checkPrivate(file, current); err != nil {
		return nil, nil, fmt.Errorf("%q must be a private regular file: %w", path, err)
	}
	content, err := io.ReadAll(io.LimitReader(file, limit+1))
	if err != nil {
		return nil, nil, err
	}
	if int64(len(content)) > limit {
		return nil, nil, fmt.Errorf("%q exceeds the state file size limit", path)
	}
	return content, info, nil
}

func CheckPrivateDirectory(path string) error {
	info, err := os.Lstat(path)
	if err != nil {
		return err
	}
	if !info.IsDir() {
		return fmt.Errorf("%q must be a private directory", path)
	}
	if err := checkPrivateDirectory(path, info); err != nil {
		return fmt.Errorf("%q must be a private directory: %w", path, err)
	}
	return nil
}

// CreatePrivateTemp restricts a new staging file before callers write secrets.
func CreatePrivateTemp(directory, pattern string) (*os.File, error) {
	file, err := os.CreateTemp(directory, pattern)
	if err != nil {
		return nil, err
	}
	if err := protectPrivate(file.Name(), false); err != nil {
		file.Close()
		os.Remove(file.Name())
		return nil, err
	}
	return file, nil
}

// MkdirPrivateTemp restricts a new staging directory and the files it will contain.
func MkdirPrivateTemp(directory, pattern string) (string, error) {
	path, err := os.MkdirTemp(directory, pattern)
	if err != nil {
		return "", err
	}
	if err := protectPrivate(path, true); err != nil {
		os.Remove(path)
		return "", err
	}
	return path, nil
}

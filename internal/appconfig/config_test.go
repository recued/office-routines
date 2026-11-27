package appconfig

import (
	"os"
	"path/filepath"
	"testing"
)

func TestUserPathReusesOfficeRelayProfile(t *testing.T) {
	config := t.TempDir()
	path, err := userPath(config, "recipes")
	if want := filepath.Join(config, "OfficeRoutines", "recipes"); err != nil || path != want {
		t.Fatalf("new profile: %q, %v, want %q", path, err, want)
	}
	legacy := filepath.Join(config, "OfficeRelay")
	if err := os.MkdirAll(legacy, 0o700); err != nil {
		t.Fatal(err)
	}
	for _, name := range []string{"recipes", "excel-8765.enrollment"} {
		path, err := userPath(config, name)
		if want := filepath.Join(legacy, name); err != nil || path != want {
			t.Fatalf("upgraded profile: %q, %v, want %q", path, err, want)
		}
	}
}

func TestEnvSupportsLegacyConfiguration(t *testing.T) {
	t.Setenv("OFFICERELAY_TEST_CONFIG", "existing")
	if got := Env("TEST_CONFIG"); got != "existing" {
		t.Fatalf("legacy configuration: %q", got)
	}
	t.Setenv("OFRT_TEST_CONFIG", "current")
	if got := Env("TEST_CONFIG"); got != "current" {
		t.Fatalf("current configuration: %q", got)
	}
}

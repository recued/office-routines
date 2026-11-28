package officecli

import (
	"os"
	"path/filepath"
	"regexp"
	"strings"
	"testing"
)

func TestAVersionOutsideTheTestedReleasesIsNamed(t *testing.T) {
	for version, want := range map[string]string{
		OldestTested:         "",
		NewestTested:         "",
		"1.0.150":            "",
		"v1.0.160\n":         "",
		"1.0.150+abc123":     "",
		"1.0.142":            "older than 1.0.143",
		"0.9.999":            "older than 1.0.143",
		"1.0.164":            "newer than 1.0.163",
		"1.1":                "newer than 1.0.163",
		"2":                  "newer than 1.0.163",
		"":                   "cannot read",
		"officecli, unknown": "cannot read",
		"1.0.x":              "cannot read",
	} {
		got := VersionWarning(version)
		if want == "" && got != "" || want != "" && !strings.Contains(got, want) {
			t.Errorf("VersionWarning(%q) = %q; want %q", version, got, want)
		}
	}
	if TestedRange() != "1.0.143 to 1.0.163" {
		t.Fatalf("TestedRange = %q", TestedRange())
	}
}

// CI tests against the newest tested release, so the two move together.
func TestCIInstallsTheNewestTestedOfficeCLI(t *testing.T) {
	workflow, err := os.ReadFile(filepath.Join("..", "..", ".github", "workflows", "ci.yml"))
	if err != nil {
		t.Fatal(err)
	}
	pinned := regexp.MustCompile(`(?m)^\s*OFFICECLI_VERSION:\s*(\S+)\s*$`).FindAllStringSubmatch(string(workflow), -1)
	if len(pinned) != 1 || pinned[0][1] != NewestTested {
		t.Fatalf("CI installs OfficeCLI %v; the newest tested release is %s", pinned, NewestTested)
	}
}

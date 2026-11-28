package officecli

import (
	"fmt"
	"strconv"
	"strings"
)

// The OfficeCLI releases OfficeRoutines is tested with. It relies on
// OfficeCLI's commands, its JSON output, and how it reads values, so a release
// outside this range may behave differently. CI installs NewestTested.
const (
	OldestTested = "1.0.143"
	NewestTested = "1.0.163"
)

// TestedRange names the releases OfficeRoutines is tested with.
func TestedRange() string {
	return OldestTested + " to " + NewestTested
}

// VersionWarning explains how an OfficeCLI version relates to the tested
// releases, or returns "" for a tested one. version is what `officecli
// --version` printed.
func VersionWarning(version string) string {
	release, ok := parseVersion(version)
	if !ok {
		return fmt.Sprintf("OfficeCLI reported a version OfficeRoutines cannot read (%q). It is tested with OfficeCLI %s.",
			strings.TrimSpace(version), TestedRange())
	}
	oldest, _ := parseVersion(OldestTested)
	newest, _ := parseVersion(NewestTested)
	switch {
	case compare(release, oldest) < 0:
		return fmt.Sprintf("OfficeCLI %s is older than %s, the oldest release OfficeRoutines is tested with. Update OfficeCLI.",
			strings.TrimSpace(version), OldestTested)
	case compare(release, newest) > 0:
		return fmt.Sprintf("OfficeCLI %s is newer than %s, the newest release OfficeRoutines is tested with. "+
			"It should work; report anything that does not.", strings.TrimSpace(version), NewestTested)
	}
	return ""
}

// parseVersion reads a dotted release number, ignoring a leading "v" and any
// build or prerelease suffix after "+" or "-".
func parseVersion(version string) ([]int, bool) {
	version = strings.TrimPrefix(strings.TrimSpace(version), "v")
	if cut := strings.IndexAny(version, "+- "); cut >= 0 {
		version = version[:cut]
	}
	if version == "" {
		return nil, false
	}
	var parts []int
	for _, piece := range strings.Split(version, ".") {
		number, err := strconv.Atoi(piece)
		if err != nil || number < 0 {
			return nil, false
		}
		parts = append(parts, number)
	}
	return parts, true
}

func compare(a, b []int) int {
	for i := 0; i < max(len(a), len(b)); i++ {
		var x, y int
		if i < len(a) {
			x = a[i]
		}
		if i < len(b) {
			y = b[i]
		}
		if x != y {
			if x < y {
				return -1
			}
			return 1
		}
	}
	return 0
}

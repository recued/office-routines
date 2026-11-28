package main

import (
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"testing"
)

// doctor names an OfficeCLI release outside the tested ones, and stays quiet
// for a tested one.
func TestDoctorSaysWhenOfficeCLIIsNotATestedRelease(t *testing.T) {
	if runtime.GOOS == "windows" {
		t.Skip("the stand-in OfficeCLI is a shell script")
	}
	for version, want := range map[string]string{"1.0.150": "", "1.0.120": "older than", "1.0.170": "newer than"} {
		program := filepath.Join(t.TempDir(), "officecli")
		if err := os.WriteFile(program, []byte("#!/bin/sh\necho "+version+"\n"), 0o700); err != nil {
			t.Fatal(err)
		}
		t.Setenv("OFRT_OFFICECLI", program)
		result := diagnose(t.Context(), "")
		if result.Backend != version || result.Tested != "1.0.143 to 1.0.163" || len(result.Errors) != 0 {
			t.Fatalf("%s: %+v", version, result)
		}
		warned := strings.Join(result.Warnings, " ")
		if want == "" && warned != "" || want != "" && !strings.Contains(warned, want) {
			t.Errorf("%s: warnings %q; want %q", version, warned, want)
		}
	}
}

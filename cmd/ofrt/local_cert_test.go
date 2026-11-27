package main

import (
	"bytes"
	"os"
	"path/filepath"
	"testing"
)

func TestLocalCertificateKeepsTheSameIdentityOnRetry(t *testing.T) {
	profile := filepath.Join(t.TempDir(), "tls")
	if code := runJob([]string{"local-cert", "--directory", profile}); code != 0 {
		t.Fatalf("create localhost certificate returned %d", code)
	}
	path := filepath.Join(profile, "localhost.crt")
	before, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	if code := runJob([]string{"local-cert", "--directory", profile}); code != 0 {
		t.Fatalf("retry localhost certificate returned %d", code)
	}
	after, err := os.ReadFile(path)
	if err != nil || !bytes.Equal(before, after) {
		t.Fatalf("retry changed the enrolled certificate: %v", err)
	}
}

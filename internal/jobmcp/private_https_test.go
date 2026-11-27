package jobmcp

import (
	"bytes"
	"crypto/x509"
	"encoding/json"
	"os"
	"path/filepath"
	"testing"
)

func TestPrivateMCPSetupTrustSurvivesRestart(t *testing.T) {
	directory := filepath.Join(t.TempDir(), "private")
	const endpoint = "https://127.0.0.1:8443/mcp"
	first, err := privateMCPSettings(directory, endpoint)
	if err != nil {
		t.Fatal(err)
	}
	exported, err := os.ReadFile(first.setupFile)
	if err != nil {
		t.Fatal(err)
	}
	if bytes.Contains(exported, []byte("PRIVATE KEY")) {
		t.Fatal("setup file exported the signing key")
	}
	var setup mcpSetup
	if err := json.Unmarshal(exported, &setup); err != nil {
		t.Fatal(err)
	}
	if setup.Endpoint != endpoint || setup.Token != first.token {
		t.Fatal("setup file does not match the listener")
	}
	roots := x509.NewCertPool()
	if !roots.AppendCertsFromPEM([]byte(setup.CA)) {
		t.Fatal("setup file has no trust anchor")
	}
	leaf, err := first.tls.GetCertificate(nil)
	if err != nil {
		t.Fatal(err)
	}
	if _, err := leaf.Leaf.Verify(x509.VerifyOptions{Roots: roots, DNSName: "127.0.0.1"}); err != nil {
		t.Fatal(err)
	}
	if err := os.Remove(first.setupFile); err != nil {
		t.Fatal(err)
	}
	second, err := privateMCPSettings(directory, endpoint)
	if err != nil {
		t.Fatal(err)
	}
	restored, err := os.ReadFile(second.setupFile)
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Equal(restored, exported) || second.token != first.token {
		t.Fatal("restarting changed the setup file or credential")
	}
	renewed, err := second.tls.GetCertificate(nil)
	if err != nil {
		t.Fatal(err)
	}
	if bytes.Equal(renewed.Leaf.Raw, leaf.Leaf.Raw) {
		t.Fatal("restarting did not issue a fresh server certificate")
	}
	if _, err := renewed.Leaf.Verify(x509.VerifyOptions{Roots: roots, DNSName: "127.0.0.1"}); err != nil {
		t.Fatal(err)
	}
	if err := renewed.Leaf.VerifyHostname("localhost"); err == nil {
		t.Fatal("the renewed certificate verified under a different name")
	}
}

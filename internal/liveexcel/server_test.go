package liveexcel

import (
	"bytes"
	"errors"
	"net"
	"os"
	"path/filepath"
	"testing"
	"time"

	"officeroutines/internal/recipes"
)

func TestLoopbackReservesBothAddressesBeforeStartup(t *testing.T) {
	v6, err := net.ListenTCP("tcp6", &net.TCPAddr{IP: net.IPv6loopback})
	if err != nil {
		t.Fatal(err)
	}
	port := v6.Addr().(*net.TCPAddr).Port
	defer v6.Close()
	if listeners, _, err := listenLoopback(port); err == nil {
		for _, listener := range listeners {
			listener.Close()
		}
		t.Fatal("occupied IPv6 loopback did not stop startup")
	}
	if err := v6.Close(); err != nil {
		t.Fatal(err)
	}
	listeners, actual, err := listenLoopback(port)
	if err != nil {
		t.Fatal(err)
	}
	defer func() {
		for _, listener := range listeners {
			listener.Close()
		}
	}()
	if actual != port || len(listeners) != 2 {
		t.Fatalf("expected both loopback addresses on port %d", port)
	}
	for _, listener := range listeners {
		address := listener.Addr().(*net.TCPAddr)
		if address.Port != port || !address.IP.IsLoopback() {
			t.Fatalf("unexpected listener %s", address)
		}
	}
}

func TestExpiredPairingCodeDoesNotRevokeEnrolledPane(t *testing.T) {
	h := newHub(t.Context(), "http://localhost:8765", "initial", &workbookEnrollment{token: "enrolled"}, recipes.Library{}, "")
	h.pairExpires = time.Now().Add(-time.Second)
	if _, err := h.authenticatePane(hello{Version: protocolVersion, PairCode: "initial"}); !errors.Is(err, errPairing) {
		t.Fatalf("expired code returned %v", err)
	}
	if _, err := h.authenticatePane(hello{Version: protocolVersion, Enrollment: "enrolled"}); err != nil {
		t.Fatal(err)
	}
	if next := h.pairingCode(); next == "initial" || next == "" {
		t.Fatal("the owner did not receive a fresh code")
	}
}

func TestConnectionRecoveryPreservesEnrollment(t *testing.T) {
	dir := t.TempDir()
	path := filepath.Join(dir, "connection.json")
	old := connection{Kind: "officerelay-excel-connection", Origin: "https://localhost:8765", Token: "ABCDEFGHIJKLMNOPQRSTUVWXYZ012345",
		Certificate: "-----BEGIN CERTIFICATE-----\nlocal test certificate"}
	closeOld, err := writeConnection(path, old)
	if err != nil {
		t.Fatal(err)
	}
	defer closeOld()
	profile := filepath.Join(dir, "profile.enrollment")
	legacy := path + ".enrollment"
	token, err := loadEnrollment(legacy, legacy)
	if err != nil {
		t.Fatal(err)
	}
	if migrated, err := loadEnrollment(profile, legacy); err != nil || migrated != token {
		t.Fatal("the durable profile did not preserve the existing enrollment")
	}
	unrelated := old
	unrelated.Origin = "https://localhost:8766"
	if cleanup, err := writeConnection(path, unrelated); err == nil {
		cleanup()
		t.Fatal("another origin replaced the connection file")
	}
	updated := old
	updated.Kind = connectionKind
	updated.Token += "-new-instance"
	closeNew, err := writeConnection(path, updated)
	if err != nil {
		t.Fatal(err)
	}
	defer closeNew()
	closeOld()
	current, err := os.ReadFile(path)
	if err != nil || !bytes.Contains(current, []byte(updated.Token)) {
		t.Fatal("the new connection file did not survive the previous instance's cleanup")
	}
	if reopened, err := loadEnrollment(profile, filepath.Join(dir, "different-connection.json.enrollment")); err != nil || reopened != token {
		t.Fatal("the durable enrollment was lost when the connection file changed")
	}
}

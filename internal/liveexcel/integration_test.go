package liveexcel_test

import (
	"context"
	"crypto/ed25519"
	"crypto/rand"
	"crypto/tls"
	"crypto/x509"
	"encoding/pem"
	"errors"
	"math/big"
	"net/http"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"
	"time"

	"github.com/coder/websocket"
	"github.com/coder/websocket/wsjson"
	"officerelay/internal/data"
	"officerelay/internal/jobs"
	"officerelay/internal/liveexcel"
)

func TestJobUsesFreshWorkbookSnapshotAndVerifiesAKeyedWrite(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 12*time.Second)
	defer cancel()
	root := t.TempDir()
	service := newCompanion(t, ctx, root)
	catalog := service.connect(t, ctx, "catalog")
	report := service.connect(t, ctx, "report")
	spec := put(t, root, "combine.json", `{
		"version":1,"kind":"pipeline",
		"sources":[
		  {"name":"catalog","columns":[{"name":"sku","type":"text"},{"name":"label","type":"text"}],
		   "provenance":{"workbook":"workbook_name","table":"table_name","row":"table_row"},
		   "files":[{"workbook":"catalog","table":"StockCatalog","columns":{"sku":"SKU","label":"Name"}}]},
		  {"name":"skus","columns":[{"name":"sku","type":"text"}],
		   "files":[{"workbook":"catalog","table":"stockcatalog","columns":{"sku":"SKU"}}]},
		  {"name":"orders","columns":[{"name":"sku","type":"text"},{"name":"amount","type":"decimal","scale":2}],
		   "files":[{"path":"orders.csv"}]}
		],
		"steps":[{"name":"joined","op":"join","left":"orders","right":"catalog","join_kind":"inner","keys":[{"left":"sku","right":"sku"}]}],
		"outputs":[{"table":"joined","file":"joined.csv"},{"table":"skus","file":"skus.csv"}]
	}`)
	put(t, root, "orders.csv", "sku,amount\n0010,0.30\n")
	for _, trial := range []struct {
		folder   string
		label    string
		revision uint64
	}{
		{"initial", "Widget", 0},
		{"edited", "Updated part", 1},
		{"replacement", "Reconnected part", 0},
	} {
		if trial.folder == "replacement" {
			catalog.CloseNow()
			client := liveexcel.NewClient(service.path)
			awaitVersion(t, ctx, client, "catalog", func(_ data.LiveVersion, err error) bool { return err != nil })
			client.Close()
			catalog = service.connect(t, ctx, "catalog")
		}
		if trial.revision != 0 {
			send(t, ctx, catalog, map[string]any{"type": "invalidate", "revision": trial.revision})
		}
		destination := filepath.Join(root, trial.folder)
		result := runJob(ctx, service.path, spec, destination)
		command := receiveCommand(t, ctx, catalog, "snapshot")
		if !slices.Equal(command.Tables, []string{"StockCatalog"}) {
			t.Fatalf("wanted one capture across projections, got %v", command.Tables)
		}
		send(t, ctx, catalog, map[string]any{"type": "batch", "id": command.ID, "revision": trial.revision, "batch": data.LiveBatch{
			Table: "StockCatalog", TableID: "stock-catalog-id", Headers: []string{"SKU", "Name"}, RowCount: 1,
		}})
		send(t, ctx, catalog, map[string]any{"type": "batch", "id": command.ID, "revision": trial.revision, "batch": data.LiveBatch{
			Table: "StockCatalog", Rows: [][]string{{"0010", trial.label}},
		}})
		send(t, ctx, catalog, map[string]any{"type": "done", "id": command.ID, "revision": trial.revision, "office_syncs": 3})
		got := <-result
		if got.err != nil || got.receipt.Reads != (data.ReadStats{SourceReads: 1, LiveSnapshots: 1, LiveTables: 1, OfficeSyncs: 3}) {
			t.Fatalf("unexpected job result: %+v, %v", got.receipt, got.err)
		}
		checkFile(t, filepath.Join(destination, "joined.csv"),
			"sku,amount,right_sku,right_label,right_workbook_name,right_table_name,right_table_row\n0010,0.30,0010,"+
				trial.label+",catalog,StockCatalog,2\n")
		checkFile(t, filepath.Join(destination, "skus.csv"), "sku\n0010\n")
	}
	update := put(t, root, "update.json", `{
		"version":1,"kind":"pipeline",
		"sources":[{"name":"values","columns":[{"name":"sku","type":"text"},{"name":"amount","type":"decimal","scale":2}],
		            "files":[{"path":"orders.csv"}]}],
		"outputs":[{"table":"values","live":{"workbook":"report","table":"Totals","keys":["sku"],
		            "columns":{"sku":"SKU","amount":"Amount"}}}]
	}`)
	result := runJob(ctx, service.path, update, "")
	patch := receiveCommand(t, ctx, report, "patch")
	if patch.Patch == nil || patch.Patch.Table != "Totals" || len(patch.Patch.Rows) != 1 ||
		!slices.Equal(patch.Patch.Rows[0], []any{"0010", 0.3}) || !slices.Equal(patch.Patch.Keys, []string{"SKU"}) {
		t.Fatalf("unexpected workbook patch: %+v", patch.Patch)
	}
	send(t, ctx, report, map[string]any{"type": "invalidate", "revision": 1})
	send(t, ctx, report, map[string]any{"type": "done", "id": patch.ID, "revision": 1, "rows": 1, "cells": 1, "office_syncs": 5})
	got := <-result
	if got.err != nil || got.receipt.Output != "report/Totals" || got.receipt.Pipeline.Live.Cells != 1 {
		t.Fatalf("unexpected verified write result: %+v, %v", got.receipt, got.err)
	}
	client := liveexcel.NewClient(service.path)
	defer client.Close()
	if _, err := client.Patch(ctx, *patch.Patch); err == nil || !strings.Contains(err.Error(), "changed or reconnected") {
		t.Fatalf("stale write request was accepted: %v", err)
	}
}

func TestCompanionRejectsAnInvalidatedSnapshot(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 6*time.Second)
	defer cancel()
	service := newCompanion(t, ctx, t.TempDir())
	peer := service.connect(t, ctx, "inventory")
	client := liveexcel.NewClient(service.path)
	defer client.Close()
	failures := make(chan error, 1)
	go func() {
		_, err := client.Capture(ctx, "inventory", []string{"Items"}, func(_ data.LiveBatch) error { return nil })
		failures <- err
	}()
	request := receiveCommand(t, ctx, peer, "snapshot")
	send(t, ctx, peer, map[string]any{"type": "batch", "id": request.ID, "revision": 0, "batch": data.LiveBatch{
		Table: "Items", TableID: "items-id", Headers: []string{"Name"},
	}})
	send(t, ctx, peer, map[string]any{"type": "invalidate", "revision": 1})
	send(t, ctx, peer, map[string]any{"type": "done", "id": request.ID, "revision": 0, "office_syncs": 2})
	if err := <-failures; err == nil || !strings.Contains(err.Error(), "changed during snapshot") {
		t.Fatalf("invalidated snapshot did not fail: %v", err)
	}
}

func TestLiveSnapshotQuotaLeavesNoPartialOutput(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 6*time.Second)
	defer cancel()
	root := t.TempDir()
	service := newCompanion(t, ctx, root)
	peer := service.connect(t, ctx, "inventory")
	spec := put(t, root, "quota.json", `{
		"version":1,"kind":"pipeline","storage":{"disk_bytes":8224},
		"sources":[{"name":"incoming","columns":[{"name":"Name","type":"text"}],
			"files":[{"workbook":"inventory","table":"Items"}]}],
		"outputs":[{"table":"incoming","file":"items.csv"}]
	}`)
	destination := filepath.Join(root, "results")
	result := runJob(ctx, service.path, spec, destination)
	request := receiveCommand(t, ctx, peer, "snapshot")
	send(t, ctx, peer, map[string]any{"type": "batch", "id": request.ID, "revision": 0, "batch": data.LiveBatch{
		Table: "Items", TableID: "items-id", Headers: []string{"Name"}, RowCount: 1,
	}})
	send(t, ctx, peer, map[string]any{"type": "batch", "id": request.ID, "revision": 0, "batch": data.LiveBatch{
		Table: "Items", Rows: [][]string{{strings.Repeat("x", 256)}},
	}})
	send(t, ctx, peer, map[string]any{"type": "done", "id": request.ID, "revision": 0, "office_syncs": 3})
	if err := (<-result).err; err == nil || !strings.Contains(err.Error(), "disk quota") {
		t.Fatalf("expected temporary disk quota error: %v", err)
	}
	if _, err := os.Stat(destination); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("incomplete snapshot left an output: %v", err)
	}
	if partial, err := filepath.Glob(filepath.Join(root, ".officerelay-*")); err != nil || len(partial) > 0 {
		t.Fatalf("snapshot staging survived failure: %v, %v", partial, err)
	}
}

func TestCancelledReaderKeepsHostSlotUntilPaneReplies(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 6*time.Second)
	defer cancel()
	service := newCompanion(t, ctx, t.TempDir())
	first := service.connect(t, ctx, "first")
	second := service.connect(t, ctx, "second")
	client := liveexcel.NewClient(service.path)
	defer client.Close()
	start := func(ctx context.Context, workbook, table string) <-chan error {
		done := make(chan error, 1)
		go func() {
			_, err := client.Capture(ctx, workbook, []string{table}, func(data.LiveBatch) error { return nil })
			done <- err
		}()
		return done
	}
	reply := func(pane *websocket.Conn, command wireCommand) {
		send(t, ctx, pane, map[string]any{"type": "batch", "id": command.ID, "batch": data.LiveBatch{
			Table: command.Tables[0], TableID: "example", Headers: []string{"Name"},
		}})
		send(t, ctx, pane, map[string]any{"type": "done", "id": command.ID, "office_syncs": 2})
	}
	firstContext, stop := context.WithCancel(ctx)
	firstResult := start(firstContext, "first", "InProgress")
	request := receiveCommand(t, ctx, first, "snapshot")
	stop()
	if err := <-firstResult; !errors.Is(err, context.Canceled) {
		t.Fatalf("expected the client to cancel, got %v", err)
	}
	queued, expire := context.WithTimeout(ctx, 150*time.Millisecond)
	defer expire()
	if err := <-start(queued, "second", "CancelledBeforeDispatch"); !errors.Is(err, context.DeadlineExceeded) {
		t.Fatalf("expected the queued client to expire, got %v", err)
	}
	reply(first, request)
	finished := start(ctx, "second", "Next")
	next := receiveCommand(t, ctx, second, "snapshot")
	if !slices.Equal(next.Tables, []string{"Next"}) {
		t.Fatalf("a second operation reached Excel before the first completed: %v", next.Tables)
	}
	reply(second, next)
	if err := <-finished; err != nil {
		t.Fatal(err)
	}
}

type runningCompanion struct {
	path, origin, pair string
	tls                *tls.Config
}

type serviceLog chan string

func (log serviceLog) Write(b []byte) (int, error) { log <- string(b); return len(b), nil }

func newCompanion(t *testing.T, ctx context.Context, dir string) runningCompanion {
	t.Helper()
	pub, key, err := ed25519.GenerateKey(rand.Reader)
	if err != nil {
		t.Fatal(err)
	}
	certificate := &x509.Certificate{
		SerialNumber: big.NewInt(1), DNSNames: []string{"localhost"},
		NotBefore: time.Now().Add(-time.Hour), NotAfter: time.Now().Add(time.Hour),
		KeyUsage: x509.KeyUsageDigitalSignature, ExtKeyUsage: []x509.ExtKeyUsage{x509.ExtKeyUsageServerAuth},
	}
	der, err := x509.CreateCertificate(rand.Reader, certificate, certificate, pub, key)
	if err != nil {
		t.Fatal(err)
	}
	private, err := x509.MarshalPKCS8PrivateKey(key)
	if err != nil {
		t.Fatal(err)
	}
	certPEM := pem.EncodeToMemory(&pem.Block{Type: "CERTIFICATE", Bytes: der})
	certPath := put(t, dir, "cert.pem", string(certPEM))
	keyPath := put(t, dir, "key.pem", string(pem.EncodeToMemory(&pem.Block{Type: "PRIVATE KEY", Bytes: private})))
	for _, name := range []string{"pane.html", "pane.js", "pane.css", "excel.js"} {
		put(t, dir, name, "test add-in asset")
	}
	path := filepath.Join(dir, "connection.json")
	logs := make(serviceLog, 4)
	stopped := make(chan error, 1)
	serverContext, stop := context.WithCancel(ctx)
	t.Cleanup(func() {
		stop()
		if err := <-stopped; err != nil {
			t.Errorf("companion shutdown: %v", err)
		}
		if _, err := os.Stat(path); !errors.Is(err, os.ErrNotExist) {
			t.Errorf("companion connection file survived shutdown: %v", err)
		}
	})
	go func() {
		stopped <- liveexcel.Serve(serverContext, liveexcel.ServeOptions{
			Assets: dir, Certificate: certPath, PrivateKey: keyPath, ConnectionFile: path,
		}, logs)
	}()
	var origin, pair string
	for origin == "" || pair == "" {
		select {
		case log := <-logs:
			if addr, ok := strings.CutPrefix(strings.TrimSpace(log), "Excel pane "); ok {
				origin = strings.TrimSuffix(addr, "/pane.html")
			}
			if code, ok := strings.CutPrefix(strings.TrimSpace(log), "Pairing code "); ok {
				pair = code
			}
		case err := <-stopped:
			stopped <- err
			t.Fatalf("companion exited at launch: %v", err)
		case <-ctx.Done():
			t.Fatal("companion startup timed out")
		}
	}
	roots := x509.NewCertPool()
	roots.AppendCertsFromPEM(certPEM)
	return runningCompanion{path: path, origin: origin, pair: pair, tls: &tls.Config{RootCAs: roots, MinVersion: tls.VersionTLS12}}
}

func (s runningCompanion) connect(t *testing.T, ctx context.Context, alias string) *websocket.Conn {
	t.Helper()
	conn, _, err := websocket.Dial(ctx, "wss"+strings.TrimPrefix(s.origin, "https")+"/bridge", &websocket.DialOptions{
		HTTPHeader: http.Header{"Origin": []string{s.origin}}, HTTPClient: &http.Client{Transport: &http.Transport{TLSClientConfig: s.tls}},
	})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = conn.CloseNow() })
	send(t, ctx, conn, map[string]any{"protocol": 1, "workbook": alias, "pair_code": s.pair})
	var ready struct {
		Type    string
		Binding string
	}
	if err := wsjson.Read(ctx, conn, &ready); err != nil || ready.Type != "ready" || ready.Binding == "" {
		t.Fatalf("workbook connection failed: %+v, %v", ready, err)
	}
	return conn
}

type jobResult struct {
	receipt jobs.Receipt
	err     error
}

func runJob(ctx context.Context, connection, spec, output string) <-chan jobResult {
	done := make(chan jobResult, 1)
	go func() {
		receipt, err := jobs.Run(ctx, jobs.Options{JobPath: spec, OutputPath: output}, nil, connection)
		done <- jobResult{receipt, err}
	}()
	return done
}

type wireCommand struct {
	Type   string
	ID     string
	Tables []string
	Patch  *data.LivePatch
}

func receiveCommand(t *testing.T, ctx context.Context, conn *websocket.Conn, kind string) wireCommand {
	t.Helper()
	var command wireCommand
	if err := wsjson.Read(ctx, conn, &command); err != nil || command.Type != kind || command.ID == "" {
		t.Fatalf("expected %s command, got %+v, %v", kind, command, err)
	}
	return command
}

func send(t *testing.T, ctx context.Context, conn *websocket.Conn, message any) {
	t.Helper()
	if err := wsjson.Write(ctx, conn, message); err != nil {
		t.Fatal(err)
	}
}

func awaitVersion(t *testing.T, ctx context.Context, client *liveexcel.Client, alias string, found func(data.LiveVersion, error) bool) {
	t.Helper()
	for ctx.Err() == nil {
		version, err := client.Version(ctx, alias)
		if found(version, err) {
			return
		}
		time.Sleep(5 * time.Millisecond)
	}
	t.Fatal("workbook version did not settle")
}

func put(t *testing.T, dir, name, value string) string {
	t.Helper()
	path := filepath.Join(dir, name)
	if err := os.WriteFile(path, []byte(value), 0o600); err != nil {
		t.Fatal(err)
	}
	return path
}

func checkFile(t *testing.T, path, want string) {
	t.Helper()
	actual, err := os.ReadFile(path)
	if err != nil || string(actual) != want {
		t.Fatalf("saved %s: got %q, %v; want %q", filepath.Base(path), actual, err, want)
	}
}

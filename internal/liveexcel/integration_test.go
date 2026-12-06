package liveexcel_test

import (
	"bytes"
	"context"
	"crypto/ed25519"
	"crypto/rand"
	"crypto/tls"
	"crypto/x509"
	"encoding/json"
	"encoding/pem"
	"errors"
	"math/big"
	"net/http"
	"net/url"
	"os"
	"path/filepath"
	"reflect"
	"slices"
	"strings"
	"sync"
	"testing"
	"time"

	"github.com/coder/websocket"
	"github.com/coder/websocket/wsjson"
	"github.com/modelcontextprotocol/go-sdk/mcp"
	"officeroutines/internal/data"
	"officeroutines/internal/jobmcp"
	"officeroutines/internal/jobs"
	"officeroutines/internal/liveexcel"
	"officeroutines/internal/ooxml"
	"officeroutines/internal/recipes"
)

func TestPaneDesktopShortcutRequiresAConnectionAndLauncher(t *testing.T) {
	for _, enabled := range []bool{true, false} {
		name := "without launcher"
		if enabled {
			name = "with launcher"
		}
		t.Run(name, func(t *testing.T) {
			ctx, cancel := context.WithTimeout(t.Context(), 5*time.Second)
			defer cancel()
			opened := make(chan struct{}, 1)
			options := liveexcel.ServeOptions{WorkbookJob: jobs.RunWorkbookPane, DocumentJob: jobs.RunDocumentPane}
			if enabled {
				options.OpenDesktop = func(context.Context) error {
					opened <- struct{}{}
					return nil
				}
			}
			service := launchCompanion(t, ctx, t.TempDir(), options, nil)
			_, rejected := service.hello(t, ctx, map[string]any{"protocol": 1, "workbook": "report", "pair_code": "wrong"})
			if rejected.Type != "error" || rejected.DesktopApp {
				t.Fatalf("unpaired pane received %+v", rejected)
			}
			conn, ready := service.hello(t, ctx, map[string]any{
				"protocol": 1, "workbook": "report", "pair_code": service.pair,
			})
			if ready.Type != "ready" || ready.DesktopApp != enabled {
				t.Fatalf("paired pane received %+v", ready)
			}
			send(t, ctx, conn, map[string]any{
				"type": "workbook-job", "id": "open-app", "job": map[string]string{"action": "open-desktop"},
			})
			var reply struct{ Type, ID, Message string }
			if err := wsjson.Read(ctx, conn, &reply); err != nil {
				t.Fatal(err)
			}
			if reply.Type != "workbook-job" || reply.ID != "open-app" || (reply.Message == "") != enabled {
				t.Fatalf("desktop shortcut returned %+v", reply)
			}
			select {
			case <-opened:
				if !enabled {
					t.Fatal("desktop opened without a launcher")
				}
			default:
				if enabled {
					t.Fatal("desktop launcher was not called")
				}
			}
		})
	}
}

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
	if partial, err := filepath.Glob(filepath.Join(root, ".ofrt-*")); err != nil || len(partial) > 0 {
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

func TestEnrollmentUsesFilePathsAndShortcutsAcrossRestart(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 12*time.Second)
	defer cancel()
	root := t.TempDir()
	canonical, err := filepath.EvalSymlinks(root)
	if err != nil {
		t.Fatal(err)
	}
	catalog := put(t, root, "catalog plan.xlsx", "catalog identity")
	report := put(t, root, "report.xlsx", "report identity")
	other := put(t, root, "unselected.xlsx", "unselected identity")
	config := put(t, root, "workbooks.json", `{"catalog":"catalog plan.xlsx","report":"report.xlsx"}`)
	workbookURL := func(name string) string {
		path := filepath.ToSlash(name)
		if !strings.HasPrefix(path, "/") {
			path = "/" + path
		}
		return (&url.URL{Scheme: "file", Path: path}).String()
	}
	first := startCompanion(t, ctx, root, config)
	_, wrong := first.hello(t, ctx, map[string]any{"protocol": 1, "workbook": "catalog", "pair_code": first.pair, "document": workbookURL(report)})
	if wrong.Type != "error" || wrong.Enrollment != "" {
		t.Fatal("the pairing code allowed the wrong selected path to bind")
	}
	_, entered := first.hello(t, ctx, map[string]any{"protocol": 1, "pair_code": first.pair, "document": workbookURL(catalog)})
	if entered.Type != "ready" || entered.Workbook != filepath.Join(canonical, "catalog plan.xlsx") ||
		entered.Alias != "catalog" || entered.Enrollment == "" {
		t.Fatal("the workbook did not enroll with its file ID and configured shortcut")
	}
	_, automatic := first.hello(t, ctx, map[string]any{"protocol": 1, "document": workbookURL(report), "enrollment": entered.Enrollment})
	if automatic.Type != "ready" || automatic.Workbook != filepath.Join(canonical, "report.xlsx") ||
		automatic.Alias != "report" || automatic.Binding == "" {
		t.Fatal("the selected report did not connect with the host enrollment")
	}
	_, unselected := first.hello(t, ctx, map[string]any{"protocol": 1, "document": workbookURL(other), "enrollment": entered.Enrollment})
	if unselected.Type != "ready" || unselected.Workbook != filepath.Join(canonical, "unselected.xlsx") || unselected.Alias != "" {
		t.Fatal("an enrolled workbook outside the alias list did not connect by path")
	}
	_, blank := first.hello(t, ctx, map[string]any{"protocol": 1, "enrollment": entered.Enrollment})
	if blank.Type != "ready" || !strings.HasPrefix(blank.Workbook, "session:") {
		t.Fatal("an unsaved workbook did not receive a live session ID")
	}
	_, remote := first.hello(t, ctx, map[string]any{"protocol": 1, "document": "https://example.test/report.xlsx", "workbook": "remote", "enrollment": entered.Enrollment})
	if remote.Type != "ready" || remote.Alias != "remote" {
		t.Fatal("a workbook with only a remote URL could no longer connect with an explicit alias")
	}
	first.shutdown()
	second := startCompanion(t, ctx, root, config)
	_, reopened := second.hello(t, ctx, map[string]any{"protocol": 1, "document": workbookURL(report), "enrollment": entered.Enrollment})
	if reopened.Type != "ready" || reopened.Workbook != automatic.Workbook || reopened.Binding == "" || reopened.Binding == automatic.Binding {
		t.Fatal("a service restart did not reuse enrollment with a fresh workbook binding")
	}
	client := liveexcel.NewClient(second.path)
	defer client.Close()
	for _, name := range []string{"report", report} {
		awaitVersion(t, ctx, client, name, func(v data.LiveVersion, err error) bool {
			return err == nil && v.Binding == reopened.Binding
		})
	}
}

func TestAliasChangesKeepTheLiveWorkbookBinding(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 12*time.Second)
	defer cancel()
	root := t.TempDir()
	workbook := put(t, root, "report.xlsx", "report identity")
	companion := newCompanion(t, ctx, root)
	conn, ready := companion.hello(t, ctx, map[string]any{
		"protocol": 1, "workbook": "report", "pair_code": companion.pair, "document": workbook,
	})
	if ready.Type != "ready" || ready.Binding == "" {
		t.Fatalf("report pane failed to connect: %+v", ready)
	}
	companion.connect(t, ctx, "catalog")
	client := liveexcel.NewClient(companion.path)
	defer client.Close()

	changeAlias := func(alias string) paneReply {
		t.Helper()
		send(t, ctx, conn, map[string]string{"type": "alias", "alias": alias})
		var reply paneReply
		if err := wsjson.Read(ctx, conn, &reply); err != nil || reply.Type != "alias" {
			t.Fatalf("expected an alias reply, got %+v, %v", reply, err)
		}
		return reply
	}
	checkBinding := func(name string) {
		t.Helper()
		version, err := client.Version(ctx, name)
		if err != nil || version.Binding != ready.Binding {
			t.Fatalf("%q lost its workbook binding: %+v, %v", name, version, err)
		}
	}

	if reply := changeAlias("monthly"); reply.Message != "" || reply.Alias != "monthly" {
		t.Fatalf("alias could not be changed: %+v", reply)
	}
	checkBinding(workbook)
	checkBinding("monthly")
	if _, err := client.Version(ctx, "report"); err == nil {
		t.Fatal("the old alias still resolves")
	}
	if reply := changeAlias("catalog"); reply.Message == "" {
		t.Fatal("an alias in use by another workbook was accepted")
	}
	checkBinding("monthly")
	if reply := changeAlias(""); reply.Message != "" || reply.Alias != "" {
		t.Fatalf("optional alias could not be removed: %+v", reply)
	}
	checkBinding(workbook)
	if _, err := client.Version(ctx, "monthly"); err == nil {
		t.Fatal("the removed alias still resolves")
	}
}

func TestOwnerRevokesEnrollmentAcrossRestart(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 12*time.Second)
	defer cancel()
	root := t.TempDir()
	service := newCompanion(t, ctx, root)
	pane, ready := service.hello(t, ctx, map[string]any{"protocol": 1, "workbook": "report", "pair_code": service.pair})
	if ready.Type != "ready" || ready.Enrollment == "" {
		t.Fatal("the initial pane did not enroll")
	}
	owner := liveexcel.NewClient(service.path)
	defer owner.Close()
	next, err := owner.PairingCode(ctx)
	if err != nil || next == "" || next == service.pair {
		t.Fatalf("the owner could not get the current pairing code: %v", err)
	}
	_, consumed := service.hello(t, ctx, map[string]any{"protocol": 1, "workbook": "another", "pair_code": service.pair})
	if consumed.Type != "error" {
		t.Fatal("the used pairing code was accepted again")
	}
	code, err := owner.ForgetExcel(ctx)
	if err != nil || code == next || code == "" {
		t.Fatalf("the owner did not receive a fresh pairing code: %v", err)
	}
	var message paneReply
	if err := wsjson.Read(ctx, pane, &message); err == nil || ctx.Err() != nil {
		t.Fatal("the revoked pane did not disconnect")
	}
	for field, value := range map[string]string{"enrollment": ready.Enrollment, "pair_code": next} {
		_, reply := service.hello(t, ctx, map[string]any{"protocol": 1, "workbook": "report", field: value})
		if reply.Type != "error" {
			t.Fatalf("the revoked %s still allowed enrollment", field)
		}
	}
	_, enrolled := service.hello(t, ctx, map[string]any{"protocol": 1, "workbook": "report", "pair_code": code})
	if enrolled.Type != "ready" || enrolled.Enrollment == "" || enrolled.Enrollment == ready.Enrollment {
		t.Fatal("the new code did not connect with a rotated enrollment")
	}
	service.shutdown()
	restarted := newCompanion(t, ctx, root)
	_, stale := restarted.hello(t, ctx, map[string]any{"protocol": 1, "workbook": "report", "enrollment": ready.Enrollment})
	_, current := restarted.hello(t, ctx, map[string]any{"protocol": 1, "workbook": "report", "enrollment": enrolled.Enrollment})
	if stale.Type != "error" || current.Type != "ready" {
		t.Fatal("the enrollment rotation did not survive restart")
	}
}

func TestPaneRecipeCanPreviewAndReplayOnItsOwnConnection(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 12*time.Second)
	defer cancel()
	root := t.TempDir()
	companion := newCompanion(t, ctx, root)
	conn, _ := companion.hello(t, ctx, map[string]any{"protocol": 1, "workbook": "report", "pair_code": companion.pair, "recipe_preview": true})
	request := func(id, action string, args map[string]any) {
		args["action"] = action
		send(t, ctx, conn, map[string]any{"type": "recipe", "id": id, "recipe": args})
	}
	reply := func(id string) json.RawMessage {
		var result struct {
			Type, ID, Message string
			Recipes           json.RawMessage
		}
		if err := wsjson.Read(ctx, conn, &result); err != nil || result.Type != "recipe" || result.ID != id || result.Message != "" {
			t.Fatalf("recipe request %s failed: %+v, %v", id, result, err)
		}
		return result.Recipes
	}
	request("save", "save", map[string]any{"name": "recorded", "draft": json.RawMessage(`{
		"version":1,"table":"Totals","key":"branch","changes":[
		{"row":"North","column":"total","value":5},
		{"row":"South","column":"Owner note","value":null}]}`)})
	_ = reply("save")
	previewID := strings.Repeat("a", 64)
	var recipeKey string
	for _, preview := range []bool{true, false} {
		options := map[string]any{"name": "recorded", "preview": preview}
		if !preview {
			options["preview_id"] = previewID
		}
		request("run", "apply", map[string]any{"options": options})
		command := receiveCommand(t, ctx, conn, "patch")
		patch := command.Patch
		if patch == nil || patch.Preview != preview || len(patch.Mask) != 2 || !patch.Mask[0][1] || patch.Mask[0][2] ||
			patch.Mask[1][1] || !patch.Mask[1][2] || patch.Rows[1][2] != nil || patch.Version.Binding == "" {
			t.Fatalf("unexpected sparse replay request: %+v", patch)
		}
		if preview {
			recipeKey = patch.PreviewRecipe
			if !data.ValidPreviewID(recipeKey) || patch.PreviewID != "" {
				t.Fatalf("no preview was requested from the capable pane: %+v", patch)
			}
		} else if patch.PreviewID != previewID || patch.PreviewRecipe != recipeKey {
			t.Fatalf("apply did not forward its matching preview: %+v", patch)
		}
		send(t, ctx, conn, map[string]any{"type": "done", "id": command.ID, "rows": 2, "cells": 2, "preview_id": previewID})
		if payload := reply("run"); !bytes.Contains(payload, []byte(`"cells":2`)) || !bytes.Contains(payload, []byte(previewID)) {
			t.Fatalf("recipe reply omitted the live result: %s", payload)
		}
	}
	request("runs", "runs", map[string]any{})
	var history struct{ Runs []recipes.Run }
	if err := json.Unmarshal(reply("runs"), &history); err != nil || len(history.Runs) != 1 ||
		history.Runs[0].Status != "verified" || history.Runs[0].Cells != 2 || history.Runs[0].Finished == nil {
		t.Fatalf("expected one verified write and no preview receipt: %+v, %v", history.Runs, err)
	}
	request("interrupted", "apply", map[string]any{"options": map[string]any{"name": "recorded"}})
	_ = receiveCommand(t, ctx, conn, "patch")
	_ = conn.CloseNow()
	conn = companion.connect(t, ctx, "new-pane")
	for ctx.Err() == nil {
		request("recover", "runs", map[string]any{})
		if err := json.Unmarshal(reply("recover"), &history); err != nil || len(history.Runs) != 2 {
			t.Fatalf("expected a durable run after disconnect: %+v, %v", history.Runs, err)
		}
		if slices.ContainsFunc(history.Runs, func(run recipes.Run) bool {
			return run.Status == "unconfirmed" && run.Finished != nil
		}) {
			return
		}
		time.Sleep(10 * time.Millisecond)
	}
	t.Fatal("lost live write did not settle as unconfirmed after reconnect")
}

func TestLiveSelectionPatchChecksPaneSupportAndReadback(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 10*time.Second)
	defer cancel()
	companion := newCompanion(t, ctx, t.TempDir())
	companion.connect(t, ctx, "older-pane")
	client := liveexcel.NewClient(companion.path)
	defer client.Close()
	guarded := data.LivePatch{Workbook: "older-pane", PreviewID: strings.Repeat("a", 64), PreviewRecipe: strings.Repeat("b", 64),
		Table: "Sales", Headers: []string{"SKU", "Jan"}, Keys: []string{"SKU"}, Rows: [][]any{{"007", 19}}}
	guarded.Version, _ = client.Version(ctx, guarded.Workbook)
	if _, err := client.Patch(ctx, guarded); err == nil || !strings.Contains(err.Error(), "updated OfficeRoutines pane") {
		t.Fatalf("the older pane was allowed to receive a guarded write: %v", err)
	}
	version, err := client.Version(ctx, "older-pane")
	if err != nil {
		t.Fatal(err)
	}
	target := &data.ExcelSelection{Table: "Sales", Column: "Amount"}
	patch := data.LivePatch{Workbook: "older-pane", Version: version, Selection: target,
		Table: "Sales", Headers: []string{"SKU", "Amount"}, Keys: []string{"SKU"}, Rows: [][]any{{"S-1", 42}}}
	if _, err := client.Patch(ctx, patch); err == nil || !strings.Contains(err.Error(), "updated OfficeRoutines pane") {
		t.Fatalf("mixed selection and cell patch was accepted by an older pane: %v", err)
	}

	code, err := client.PairingCode(ctx)
	if err != nil {
		t.Fatal(err)
	}
	conn, ready := companion.hello(t, ctx, map[string]any{
		"protocol": 1, "workbook": "review", "pair_code": code, "recipe_selection": true,
	})
	if ready.Type != "ready" {
		t.Fatalf("updated pane failed to connect: %+v", ready)
	}
	patch = data.LivePatch{Workbook: "review", Version: data.LiveVersion{Binding: ready.Binding}, Selection: target}
	type outcome struct {
		result data.LiveWrite
		err    error
	}
	for _, selection := range []string{"Sales!B2:B4", ""} {
		reply := make(chan outcome, 1)
		go func() {
			result, err := client.Patch(ctx, patch)
			reply <- outcome{result, err}
		}()
		command := receiveCommand(t, ctx, conn, "patch")
		if command.Patch == nil || command.Patch.Selection == nil || *command.Patch.Selection != *target || len(command.Patch.Rows) != 0 {
			t.Fatalf("unexpected selection-only request: %+v", command.Patch)
		}
		send(t, ctx, conn, map[string]any{"type": "done", "id": command.ID, "selection": selection})
		got := <-reply
		if selection == "" {
			if !liveexcel.WriteUnconfirmed(got.err) {
				t.Fatalf("missing selection readback did not mark the write unconfirmed: %v", got.err)
			}
		} else if got.err != nil || got.result.Selection != selection || got.result.Cells != 0 {
			t.Fatalf("selection readback was lost: %+v", got)
		}
	}
}

func TestMCPKeyedSelectionCanPreviewApplyAndRecover(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 10*time.Second)
	defer cancel()
	companion := newCompanion(t, ctx, t.TempDir())
	_, older := companion.hello(t, ctx, map[string]any{
		"protocol": 1, "workbook": "old-select", "pair_code": companion.pair, "recipe_selection": true,
	})
	if older.Type != "ready" {
		t.Fatalf("older pane failed to connect: %+v", older)
	}
	companionClient := liveexcel.NewClient(companion.path)
	defer companionClient.Close()
	code, err := companionClient.PairingCode(ctx)
	if err != nil {
		t.Fatal(err)
	}
	conn, ready := companion.hello(t, ctx, map[string]any{
		"protocol": 1, "workbook": "report", "pair_code": code,
		"recipe_selection": true, "recipe_row_selection": true, "recipe_preview": true,
	})
	if ready.Type != "ready" {
		t.Fatalf("updated pane failed to connect: %+v", ready)
	}
	library, err := recipes.Open(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	serverTransport, clientTransport := mcp.NewInMemoryTransports()
	server := jobmcp.NewServer(data.NewCache(0), companion.path, library, nil)
	serverSession, err := server.Connect(ctx, serverTransport, nil)
	if err != nil {
		t.Fatal(err)
	}
	defer serverSession.Close()
	client := mcp.NewClient(&mcp.Implementation{Name: "selection-test", Version: "1"}, nil)
	session, err := client.Connect(ctx, clientTransport, nil)
	if err != nil {
		t.Fatal(err)
	}
	defer session.Close()

	key := "019"
	target := data.ExcelSelection{Table: "Sales", Row: &data.ExcelRowSelection{
		ExcelRowKey: data.ExcelRowKey{KeyColumn: "SKU", Value: &key}, Columns: []string{"Jan", "Mar"},
	}}
	call := func(args map[string]any) (*mcp.CallToolResult, error) {
		return session.CallTool(ctx, &mcp.CallToolParams{Name: "officeroutines_select_excel", Arguments: args})
	}
	refused, err := call(map[string]any{"workbook": "old-select", "selection": target, "preview": true})
	if err != nil || !refused.IsError || !strings.Contains(refused.Content[0].(*mcp.TextContent).Text, "keyed row selection") {
		t.Fatalf("old pane received a keyed row selection: %+v, %v", refused, err)
	}

	const address = "Sheet1!B3,Sheet1!D3"
	previewID := strings.Repeat("c", 64)
	for _, preview := range []bool{true, false} {
		args := map[string]any{"workbook": "report", "selection": target, "preview": preview}
		if !preview {
			args["preview_id"], args["run_id"] = previewID, "select-row"
		}
		type outcome struct {
			result *mcp.CallToolResult
			err    error
		}
		result := make(chan outcome, 1)
		go func() {
			reply, err := call(args)
			result <- outcome{reply, err}
		}()
		command := receiveCommand(t, ctx, conn, "patch")
		patch := command.Patch
		if patch == nil || patch.Selection == nil || !reflect.DeepEqual(*patch.Selection, target) ||
			patch.Preview != preview || patch.Workbook != "report" || patch.Version.Binding != ready.Binding ||
			len(patch.Rows) != 0 || !data.ValidPreviewID(patch.PreviewRecipe) || (!preview && patch.PreviewID != previewID) {
			t.Fatalf("unexpected selection request sent to the pane: %+v", patch)
		}
		send(t, ctx, conn, map[string]any{"type": "done", "id": command.ID, "selection": address, "preview_id": previewID})
		reply := <-result
		if reply.err != nil || reply.result.IsError {
			t.Fatalf("selection MCP call failed: %+v", reply)
		}
		raw, err := json.Marshal(reply.result.StructuredContent)
		if err != nil {
			t.Fatal(err)
		}
		var receipt recipes.Receipt
		if err := json.Unmarshal(raw, &receipt); err != nil || len(receipt.Targets) != 1 ||
			receipt.Targets[0].Selection != address || receipt.Targets[0].Cells != 0 ||
			receipt.PreviewID != previewID || receipt.Preview != preview {
			t.Fatalf("selection result was not returned: %s, %v", raw, err)
		}
		if want := !preview; (receipt.RunID == "select-row") != want {
			t.Fatalf("selection run ID was %q for preview=%t", receipt.RunID, preview)
		}
	}
	run, err := library.ReadRun("select-row", "test")
	if err != nil || run.Status != "verified" || run.Selection != address || run.Recipe != recipes.SelectExcelName {
		t.Fatalf("selection could not be recovered: %+v, %v", run, err)
	}
}

func TestLiveSumRequiresASupportingPaneAndAVerifiedValue(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 10*time.Second)
	defer cancel()
	companion := newCompanion(t, ctx, t.TempDir())
	companion.connect(t, ctx, "older-pane")
	client := liveexcel.NewClient(companion.path)
	defer client.Close()
	version, err := client.Version(ctx, "older-pane")
	if err != nil {
		t.Fatal(err)
	}
	sum := data.ExcelSum{Source: data.ExcelSelection{Table: "Sales", Column: "Amount"},
		Destination: data.ExcelCellRef{Worksheet: "Sales", Cell: "D9"}}
	patch := data.LivePatch{Workbook: "older-pane", Version: version, Sum: &sum}
	if _, err := client.Patch(ctx, patch); err == nil || !strings.Contains(err.Error(), "updated OfficeRoutines pane") {
		t.Fatalf("the older pane was allowed to run a SUM: %v", err)
	}
	code, err := client.PairingCode(ctx)
	if err != nil {
		t.Fatal(err)
	}
	pane, ready := companion.hello(t, ctx, map[string]any{"protocol": 1, "workbook": "review", "pair_code": code, "recipe_sum": true})
	patch.Workbook, patch.Version = "review", data.LiveVersion{Binding: ready.Binding}
	mixed := patch
	mixed.Table, mixed.Headers, mixed.Keys = "Sales", []string{"SKU", "Amount"}, []string{"SKU"}
	mixed.Rows = [][]any{{"A", 42}}
	if _, err := client.Patch(ctx, mixed); err == nil || !strings.Contains(err.Error(), "table edits followed by SUM") {
		t.Fatalf("a pane with standalone SUM could have skipped the table edits: %v", err)
	}
	type outcome struct {
		write data.LiveWrite
		err   error
	}
	zero := 0.0
	for _, value := range []*float64{nil, &zero} {
		reply := make(chan outcome, 1)
		go func() {
			write, err := client.Patch(ctx, patch)
			reply <- outcome{write, err}
		}()
		request := receiveCommand(t, ctx, pane, "patch")
		if request.Patch == nil || request.Patch.Sum == nil || *request.Patch.Sum != sum {
			t.Fatalf("the pane received a different SUM: %+v", request.Patch)
		}
		result := data.ExcelSumResult{Source: data.ExcelSelection{Worksheet: "Sales", Range: "B2:B7"},
			Destination: sum.Destination, Formula: "=SUM(B2:B7)", Value: value}
		send(t, ctx, pane, map[string]any{"type": "done", "id": request.ID, "cells": 1, "sum": result})
		got := <-reply
		if value == nil && !liveexcel.WriteUnconfirmed(got.err) {
			t.Fatalf("a write without a verified value was accepted: %v", got.err)
		}
		if value != nil && (got.err != nil || got.write.Sum == nil || got.write.Sum.Value == nil || *got.write.Sum.Value != zero) {
			t.Fatalf("the SUM result was lost: %+v", got)
		}
	}
}

func TestLiveSumsRequireAllResultsAndACompatiblePane(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 10*time.Second)
	defer cancel()
	companion := newCompanion(t, ctx, t.TempDir())
	client := liveexcel.NewClient(companion.path)
	defer client.Close()
	_, older := companion.hello(t, ctx, map[string]any{
		"protocol": 1, "workbook": "one-sum", "pair_code": companion.pair, "recipe_sum": true, "recipe_sum_edits": true,
	})
	source := data.ExcelSelection{Worksheet: "Sales", Range: "B2:B4"}
	patch := data.LivePatch{Workbook: "one-sum", Version: data.LiveVersion{Binding: older.Binding},
		Sums: []data.ExcelSum{
			{Source: source, Destination: data.ExcelCellRef{Worksheet: "Sales", Cell: "D9"}},
			{Source: source, Destination: data.ExcelCellRef{Worksheet: "Sales", Cell: "E9"}},
			{Source: source, Destination: data.ExcelCellRef{Worksheet: "Sales", Cell: "F9"}},
		}}
	if _, err := client.Patch(ctx, patch); err == nil || !strings.Contains(err.Error(), "multiple SUM formulas") {
		t.Fatalf("an older pane was allowed to run multiple SUMs: %v", err)
	}
	namedSum := data.ExcelSum{Source: source, Destination: data.ExcelCellRef{Name: "WeeklySalesTotal"}}
	namedPatch := data.LivePatch{Workbook: patch.Workbook, Version: patch.Version, Sum: &namedSum}
	if _, err := client.Patch(ctx, namedPatch); err == nil || !strings.Contains(err.Error(), "named SUM destinations") {
		t.Fatalf("an older pane was allowed to run a named SUM destination: %v", err)
	}
	rowSum := data.ExcelSum{RowSource: &data.ExcelRowSource{Table: "Sales", KeyColumn: "SKU", Key: "007", Columns: []string{"Jan", "Feb", "Mar"}},
		Destination: patch.Sums[1].Destination}
	namedPatch.Sum = &rowSum
	if _, err := client.Patch(ctx, namedPatch); err == nil || !strings.Contains(err.Error(), "keyed row SUMs") {
		t.Fatalf("an older pane was allowed to run a keyed row SUM: %v", err)
	}
	code, err := client.PairingCode(ctx)
	if err != nil {
		t.Fatal(err)
	}
	pane, ready := companion.hello(t, ctx, map[string]any{
		"protocol": 1, "workbook": "sums", "pair_code": code, "recipe_sums": true, "recipe_named_sums": true,
		"recipe_row_sums": true,
	})
	patch.Workbook, patch.Version = "sums", data.LiveVersion{Binding: ready.Binding}
	results := make([]data.ExcelSumResult, len(patch.Sums))
	for i, spec := range patch.Sums {
		results[i] = data.ExcelSumResult{Source: source, Destination: spec.Destination, Formula: "=SUM(B2:B4)", Value: new(0.0)}
	}
	patch.Sums[2] = namedSum
	results[2].DestinationName = namedSum.Destination.Name
	patch.Sums[1] = rowSum
	results[1].Source.Range = ""
	results[1].Formula = "=SUM(E7,C7,B7)"
	type outcome struct {
		write data.LiveWrite
		err   error
	}
	for _, test := range []struct {
		count     int
		confirmed bool
	}{{2, false}, {3, false}, {3, true}} {
		if test.confirmed {
			results[1].SourceCells = []string{"E7", "C7", "B7"}
		}
		reply := make(chan outcome, 1)
		go func() {
			wrote, err := client.Patch(ctx, patch)
			reply <- outcome{wrote, err}
		}()
		request := receiveCommand(t, ctx, pane, "patch")
		if request.Patch == nil || !reflect.DeepEqual(request.Patch.Sums, patch.Sums) {
			t.Fatalf("the pane received a different SUM list: %+v", request.Patch)
		}
		send(t, ctx, pane, map[string]any{"type": "done", "id": request.ID, "cells": test.count, "sums": results[:test.count]})
		got := <-reply
		if !test.confirmed && !liveexcel.WriteUnconfirmed(got.err) {
			t.Fatalf("an incomplete SUM receipt was accepted: %v", got.err)
		}
		if test.confirmed && (got.err != nil || len(got.write.Sums) != 3 || got.write.Sums[2].Value == nil || *got.write.Sums[2].Value != 0 ||
			!slices.Equal(got.write.Sums[1].SourceCells, results[1].SourceCells) ||
			got.write.Sums[2].Destination.Cell != "F9" || got.write.Sums[2].DestinationName != "WeeklySalesTotal") {
			t.Fatalf("the full SUM receipt was lost: %+v", got)
		}
	}
}

func TestDocumentTextClientReturnsTheVerifiedHostReceipt(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 6*time.Second)
	defer cancel()
	root := t.TempDir()
	path := put(t, root, "letter.docx", "local document identity")
	service := newCompanion(t, ctx, root)
	pane, ready := service.hello(t, ctx, map[string]any{
		"protocol": 1, "app": "word", "document": path, "pair_code": service.pair,
	})
	if ready.Type != "ready" {
		t.Fatalf("Word pane registration = %s, %s", ready.Type, ready.Message)
	}
	client := liveexcel.NewClient(service.path)
	defer client.Close()
	edits := []ooxml.TextEdit{{Target: "Recipient", Value: "North"}}
	if _, err := client.EditText(ctx, path, ooxml.SlidesApp, edits, false); err == nil || !strings.Contains(err.Error(), "powerpoint") {
		t.Fatalf("wrong app received a text write: %v", err)
	}

	type textResult struct {
		changes []ooxml.TextChange
		err     error
	}
	receipt := make(chan textResult, 1)
	go func() {
		changes, err := client.EditText(ctx, path, ooxml.WordApp, edits, true)
		receipt <- textResult{changes, err}
	}()
	var command struct {
		Type, ID string
		Text     struct {
			App     ooxml.App
			Edits   []ooxml.TextEdit
			Preview bool
		}
	}
	if err := wsjson.Read(ctx, pane, &command); err != nil || command.Type != "document-text" ||
		command.Text.App != ooxml.WordApp || !command.Text.Preview || !slices.Equal(command.Text.Edits, edits) {
		t.Fatalf("invalid Word preview command: %+v, %v", command, err)
	}
	changes := []ooxml.TextChange{{Target: "Recipient", Before: "Old", After: "North"}}
	send(t, ctx, pane, map[string]any{"type": "done", "id": command.ID, "text": changes})
	result := <-receipt
	if result.err != nil || !slices.Equal(result.changes, changes) {
		t.Fatalf("connected document preview = %+v, %v", result.changes, result.err)
	}
	go func() {
		changes, err := client.EditText(ctx, path, ooxml.WordApp, edits, false)
		receipt <- textResult{changes, err}
	}()
	var writeCommand struct {
		Type, ID string
		Text     struct{ Preview bool }
	}
	if err := wsjson.Read(ctx, pane, &writeCommand); err != nil || writeCommand.Type != "document-text" || writeCommand.Text.Preview {
		t.Fatalf("invalid Word write command: %+v, %v", writeCommand, err)
	}
	send(t, ctx, pane, map[string]any{
		"type": "error", "id": writeCommand.ID, "message": "write could not be verified", "uncertain": true,
	})
	if result := <-receipt; !liveexcel.WriteUnconfirmed(result.err) {
		t.Fatalf("client lost the unconfirmed write outcome: %v", result.err)
	}
}

func TestHTTPCompanionPreservesTheLocalConnectionChecks(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 8*time.Second)
	defer cancel()
	dir := t.TempDir()
	companion := launchCompanion(t, ctx, dir, liveexcel.ServeOptions{}, nil)
	if !strings.HasPrefix(companion.origin, "http://localhost:") {
		t.Fatalf("certificate-free companion origin = %q", companion.origin)
	}
	httpClient := &http.Client{Transport: &http.Transport{}}
	defer httpClient.CloseIdleConnections()
	check := func(method, path, host, origin string, expected int) {
		t.Helper()
		request, err := http.NewRequestWithContext(ctx, method, companion.origin+path, nil)
		if err != nil {
			t.Fatal(err)
		}
		if host != "" {
			request.Host = host
		}
		if origin != "" {
			request.Header.Set("Origin", origin)
		}
		response, err := httpClient.Do(request)
		if err != nil {
			t.Fatal(err)
		}
		defer response.Body.Close()
		if response.StatusCode != expected {
			t.Fatalf("%s %s status = %d, want %d", method, path, response.StatusCode, expected)
		}
	}
	check("GET", "/pane.html", "", "", http.StatusOK)
	check("GET", "/office-commands.js", "", "", http.StatusOK)
	check("GET", "/office-export.js", "", "", http.StatusOK)
	check("GET", "/recipe-prompt.js", "", "", http.StatusOK)
	check("GET", "/pane.html", "outside.example", "", http.StatusForbidden)
	check("GET", "/bridge", "", "https"+strings.TrimPrefix(companion.origin, "http"), http.StatusForbidden)
	check("POST", "/v1/pairing-code", "", "", http.StatusUnauthorized)
	_, enrolled := companion.hello(t, ctx, map[string]any{
		"protocol": 1, "workbook": "report", "pair_code": companion.pair,
	})
	if enrolled.Type != "ready" || enrolled.Binding == "" || enrolled.Enrollment == "" {
		t.Fatalf("HTTP pane could not enroll: %s", enrolled.Message)
	}
	client := liveexcel.NewClient(companion.path)
	defer client.Close()
	version, err := client.Version(ctx, "report")
	if err != nil || version.Binding != enrolled.Binding {
		t.Fatalf("local HTTP client did not resolve the enrolled pane: %+v, %v", version, err)
	}
}

type runningCompanion struct {
	path, origin, pair string
	tls                *tls.Config
	shutdown           func()
}

type serviceLog chan string

func (log serviceLog) Write(b []byte) (int, error) { log <- string(b); return len(b), nil }

func newCompanion(t *testing.T, ctx context.Context, dir string) runningCompanion {
	t.Helper()
	return startCompanion(t, ctx, dir, "")
}

func startCompanion(t *testing.T, ctx context.Context, dir, workbooks string) runningCompanion {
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
	roots := x509.NewCertPool()
	roots.AppendCertsFromPEM(certPEM)
	return launchCompanion(t, ctx, dir, liveexcel.ServeOptions{Certificate: certPath, PrivateKey: keyPath, Workbooks: workbooks},
		&tls.Config{RootCAs: roots, MinVersion: tls.VersionTLS12})
}

func launchCompanion(t *testing.T, ctx context.Context, dir string, options liveexcel.ServeOptions, tlsConfig *tls.Config) runningCompanion {
	t.Helper()
	for _, name := range []string{"pane.html", "pane.css", "pane.js", "excel.js", "recipes.js", "workbook-jobs.js", "amount-review.js", "document-pane.js", "document-text.js", "office-commands.js", "office-export.js", "recipe-prompt.js"} {
		put(t, dir, name, "test add-in asset")
	}
	path := filepath.Join(dir, "connection.json")
	options.Assets = dir
	options.ConnectionFile = path
	options.RecipeDirectory = filepath.Join(dir, "recipes")
	logs := make(serviceLog, 4)
	stopped := make(chan error, 1)
	serverContext, stop := context.WithCancel(ctx)
	shutdown := sync.OnceFunc(func() {
		stop()
		if err := <-stopped; err != nil {
			t.Errorf("companion shutdown: %v", err)
		}
		if _, err := os.Stat(path); !errors.Is(err, os.ErrNotExist) {
			t.Errorf("companion connection file survived shutdown: %v", err)
		}
	})
	t.Cleanup(shutdown)
	go func() {
		stopped <- liveexcel.Serve(serverContext, options, logs)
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
	return runningCompanion{path: path, origin: origin, pair: pair, shutdown: shutdown, tls: tlsConfig}
}

func (s runningCompanion) connect(t *testing.T, ctx context.Context, alias string) *websocket.Conn {
	t.Helper()
	client := liveexcel.NewClient(s.path)
	defer client.Close()
	code, err := client.PairingCode(ctx)
	if err != nil {
		t.Fatal(err)
	}
	conn, ready := s.hello(t, ctx, map[string]any{"protocol": 1, "workbook": alias, "pair_code": code})
	if ready.Type != "ready" || ready.Binding == "" {
		t.Fatalf("workbook connection returned %s", ready.Type)
	}
	return conn
}

type paneReply struct {
	Type, Binding, Workbook, Alias, Enrollment, Message string
	DesktopApp                                          bool `json:"desktop_app"`
}

func (s runningCompanion) hello(t *testing.T, ctx context.Context, request map[string]any) (*websocket.Conn, paneReply) {
	t.Helper()
	conn, _, err := websocket.Dial(ctx, "ws"+strings.TrimPrefix(s.origin, "http")+"/bridge", &websocket.DialOptions{
		HTTPHeader: http.Header{"Origin": []string{s.origin}}, HTTPClient: &http.Client{Transport: &http.Transport{TLSClientConfig: s.tls}},
	})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = conn.CloseNow() })
	send(t, ctx, conn, request)
	var reply paneReply
	if err := wsjson.Read(ctx, conn, &reply); err != nil {
		t.Fatalf("workbook connection failed: %v", err)
	}
	return conn, reply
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

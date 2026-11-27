package jobmcp

import (
	"bytes"
	"context"
	"encoding/json"
	"os"
	"path/filepath"
	"testing"
	"time"

	"github.com/modelcontextprotocol/go-sdk/mcp"
	"github.com/xuri/excelize/v2"

	"officeroutines/internal/documentbatch"
	"officeroutines/internal/officecli"
	"officeroutines/internal/recipes"
)

func TestSavedDocumentBatchRollsBackAndRecoversByRunID(t *testing.T) {
	if _, err := officecli.Resolve(); err != nil {
		t.Skipf("OfficeCLI unavailable: %v", err)
	}
	ctx, cancel := context.WithTimeout(t.Context(), 25*time.Second)
	defer cancel()
	root := t.TempDir()
	file := filepath.Join(root, "Batch workbook.xlsx")
	book := excelize.NewFile()
	if err := book.SetCellValue("Sheet1", "A1", "Before"); err != nil {
		t.Fatal(err)
	}
	if err := book.SaveAs(file); err != nil {
		t.Fatal(err)
	}
	book.Close()
	before, err := os.ReadFile(file)
	if err != nil {
		t.Fatal(err)
	}
	library, err := recipes.Open(filepath.Join(root, "recipes"))
	if err != nil {
		t.Fatal(err)
	}
	session := connectTestClient(t, ctx, library, nil)
	call := func(name string, args any, wantError bool) documentbatch.Receipt {
		t.Helper()
		response, err := session.CallTool(ctx, &mcp.CallToolParams{Name: name, Arguments: args})
		if err != nil || response.IsError != wantError {
			t.Fatalf("batch tool returned %+v, %v", response, err)
		}
		raw, err := json.Marshal(response.StructuredContent)
		if err != nil {
			t.Fatal(err)
		}
		var receipt documentbatch.Receipt
		if err := json.Unmarshal(raw, &receipt); err != nil {
			t.Fatal(err)
		}
		return receipt
	}
	value := "007"
	write := documentbatch.Command{Command: "set", Path: "/Sheet1/A1",
		Props: []documentbatch.Property{{Name: "value", Value: &value}}}
	request := documentbatch.Request{File: file, RunID: "failed", Commands: []documentbatch.Command{write, write}}
	request.Commands[1].Path = "/Missing/A1"
	receipt := call(documentBatchTool, request, true)
	if receipt.Status != documentbatch.RolledBack || receipt.FailedStep != 2 {
		t.Fatalf("failure receipt: %+v", receipt)
	}
	after, err := os.ReadFile(file)
	if err != nil || !bytes.Equal(before, after) {
		t.Fatalf("failed batch changed the saved file: %v", err)
	}
	session = connectTestClient(t, ctx, library, nil)
	recovered := call(readBatchRunTool, batchRunLookup{RunID: "failed"}, false)
	if recovered.Status != documentbatch.RolledBack || recovered.FailedStep != 2 || recovered.Finished == nil {
		t.Fatalf("recovered failure: %+v", recovered)
	}

	request.RunID = "success"
	request.Commands[1] = documentbatch.Command{Command: "get", Path: "/Sheet1/A1"}
	receipt = call(documentBatchTool, request, false)
	if receipt.Status != documentbatch.Verified || len(receipt.Results) != 2 {
		t.Fatalf("successful receipt: %+v", receipt)
	}
	book, err = excelize.OpenFile(file)
	if err != nil {
		t.Fatal(err)
	}
	valueRead, err := book.GetCellValue("Sheet1", "A1")
	if err != nil || valueRead != value {
		t.Fatalf("saved value = %q, %v", valueRead, err)
	}
	if err := book.SetCellValue("Sheet1", "A1", "Later edit"); err != nil {
		t.Fatal(err)
	}
	if err := book.Save(); err != nil {
		t.Fatal(err)
	}
	book.Close()
	later, err := os.ReadFile(file)
	if err != nil {
		t.Fatal(err)
	}
	receipt = call(documentBatchTool, request, false)
	after, err = os.ReadFile(file)
	if err != nil || !bytes.Equal(later, after) || receipt.Finished == nil {
		t.Fatalf("duplicate run altered the current document: %+v, %v", receipt, err)
	}
}

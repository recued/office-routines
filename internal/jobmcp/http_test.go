package jobmcp

import (
	"context"
	"crypto/sha256"
	"encoding/json"
	"io"
	"net/http"
	"net/http/httptest"
	"os"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"github.com/modelcontextprotocol/go-sdk/mcp"

	"officeroutines/internal/data"
	"officeroutines/internal/recipes"
)

func TestHTTPMCPAuthenticatesBeforeDispatch(t *testing.T) {
	ctx, cancel := context.WithTimeout(t.Context(), 5*time.Second)
	defer cancel()
	library, err := recipes.Open(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	recipe, err := recipes.Decode(strings.NewReader(`{"version":1,"table":"Sales","key":"SKU","changes":[{"row":"17","column":"Reviewed","value":true}]}`))
	if err != nil {
		t.Fatal(err)
	}
	if err := library.Save("weekly", recipe); err != nil {
		t.Fatal(err)
	}
	const token = "a2f109fd29ca00ee350af31410c272f84b4779a449d547bcaeb1e76f6351811b"
	server := NewServer(data.NewCache(0), "", library, nil)
	listener := httptest.NewServer(httpMCPHandler(server, sha256.Sum256([]byte(token))))
	defer listener.Close()
	endpoint := listener.URL + "/mcp"

	for _, tc := range []struct {
		name, auth, origin, host string
		want                     int
	}{
		{name: "missing token", want: http.StatusUnauthorized},
		{name: "wrong token", auth: "Bearer wrong", want: http.StatusUnauthorized},
		{name: "browser origin with token", auth: "Bearer " + token, origin: "null", want: http.StatusForbidden},
		{name: "untrusted loopback host", auth: "Bearer " + token, host: "remote.example", want: http.StatusForbidden},
	} {
		t.Run(tc.name, func(t *testing.T) {
			request, err := http.NewRequestWithContext(ctx, http.MethodPost, endpoint,
				strings.NewReader(`{"jsonrpc":"2.0","id":1,"method":"tools/list"}`))
			if err != nil {
				t.Fatal(err)
			}
			request.Header.Set("Content-Type", "application/json")
			request.Header.Set("Accept", "application/json, text/event-stream")
			if tc.auth != "" {
				request.Header.Set("Authorization", tc.auth)
			}
			if tc.origin != "" {
				request.Header.Set("Origin", tc.origin)
			}
			if tc.host != "" {
				request.Host = tc.host
			}
			response, err := listener.Client().Do(request)
			if err != nil {
				t.Fatal(err)
			}
			defer response.Body.Close()
			if response.StatusCode != tc.want {
				t.Fatalf("HTTP status = %d, want %d", response.StatusCode, tc.want)
			}
			if tc.want == http.StatusUnauthorized && !strings.HasPrefix(response.Header.Get("WWW-Authenticate"), "Bearer") {
				t.Fatal("the response omitted the bearer challenge")
			}
		})
	}

	client := mcp.NewClient(&mcp.Implementation{Name: "office-http-test", Version: "1"}, nil)
	session, err := client.Connect(ctx, &mcp.StreamableClientTransport{
		Endpoint: endpoint, HTTPClient: &http.Client{Transport: testBearerTransport(token)},
	}, nil)
	if err != nil {
		t.Fatal(err)
	}
	defer session.Close()
	result, err := session.CallTool(ctx, &mcp.CallToolParams{Name: listRecipesTool})
	if err != nil || result.IsError {
		t.Fatalf("list recipes: %v, %v", result, err)
	}
	raw, err := json.Marshal(result.StructuredContent)
	if err != nil {
		t.Fatal(err)
	}
	var listed recipeList
	if err := json.Unmarshal(raw, &listed); err != nil {
		t.Fatal(err)
	}
	if len(listed.Recipes) != 1 || listed.Recipes[0].Name != "weekly" {
		t.Fatalf("recipe list = %+v", listed.Recipes)
	}
}

func TestHTTPMCPRejectsUnprotectedListener(t *testing.T) {
	tokenFile := filepath.Join(t.TempDir(), "mcp.token")
	if err := os.WriteFile(tokenFile, []byte(strings.Repeat("c0", 32)+"\n"), 0o600); err != nil {
		t.Fatal(err)
	}
	ctx, cancel := context.WithTimeout(t.Context(), time.Second)
	defer cancel()
	for _, options := range []HTTPOptions{
		{Listen: "127.0.0.1:0"},
		{Listen: "0.0.0.0:0", TokenFile: tokenFile},
		{Listen: "127.0.0.1:0", TokenFile: tokenFile, Certificate: "cert.pem"},
	} {
		if err := ServeHTTP(ctx, nil, options, io.Discard); err == nil {
			t.Errorf("unprotected MCP listener was accepted: %+v", options)
		}
	}
}

type testBearerTransport string

func (token testBearerTransport) RoundTrip(request *http.Request) (*http.Response, error) {
	copy := request.Clone(request.Context())
	copy.Header.Set("Authorization", "Bearer "+string(token))
	return http.DefaultTransport.RoundTrip(copy)
}

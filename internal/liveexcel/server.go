package liveexcel

import (
	"context"
	"crypto/rand"
	"crypto/subtle"
	"crypto/tls"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"io/fs"
	"net"
	"net/http"
	"os"
	"strconv"
	"strings"
	"time"

	"officerelay/internal/data"
)

const DefaultPort = 8765

type ServeOptions struct {
	Port           int
	Certificate    string
	PrivateKey     string
	Assets         string
	ConnectionFile string
}

type connection struct {
	Origin      string `json:"origin"`
	Token       string `json:"token"`
	Certificate string `json:"certificate"`
}

type service struct {
	workbooks *hub
	token     string
	assets    fs.FS
}

type snapshotRequest struct {
	Workbook string   `json:"workbook"`
	Tables   []string `json:"tables,omitempty"`
}

var assetFiles = []string{"pane.html", "pane.css", "pane.js", "excel.js"}

// Serve hosts the task pane, browser connection, and authenticated control
// routes on loopback. The connection file belongs to this instance.
func Serve(ctx context.Context, options ServeOptions, log io.Writer) error {
	if options.Port < 0 || options.Port > 65535 || options.ConnectionFile == "" || options.Assets == "" {
		return fmt.Errorf("a valid port, connection file, and built add-in folder are required")
	}
	pem, err := os.ReadFile(options.Certificate)
	if err != nil {
		return err
	}
	key, err := os.ReadFile(options.PrivateKey)
	if err != nil {
		return err
	}
	pair, err := tls.X509KeyPair(pem, key)
	if err != nil {
		return err
	}
	if err := pair.Leaf.VerifyHostname("localhost"); err != nil {
		return err
	}
	assets := os.DirFS(options.Assets)
	for _, name := range assetFiles {
		info, err := fs.Stat(assets, name)
		if err != nil {
			return err
		}
		if !info.Mode().IsRegular() {
			return fmt.Errorf("add-in asset %s is not a regular file", name)
		}
	}
	port := strconv.Itoa(options.Port)
	listener, err := net.Listen("tcp4", "127.0.0.1:"+port)
	if err != nil {
		return err
	}
	defer listener.Close()
	port = strconv.Itoa(listener.Addr().(*net.TCPAddr).Port)
	info := connection{Origin: "https://localhost:" + port, Token: rand.Text() + rand.Text(), Certificate: string(pem)}
	remove, err := writeConnection(options.ConnectionFile, info)
	if err != nil {
		return err
	}
	defer remove()
	ctx, cancel := context.WithCancel(ctx)
	defer cancel()
	pool := newHub(ctx, info.Origin, rand.Text())
	api := &service{workbooks: pool, token: info.Token, assets: assets}
	server := &http.Server{
		Handler: api.handler(), ReadHeaderTimeout: 5 * time.Second, ReadTimeout: 10 * time.Second,
		IdleTimeout: 30 * time.Second, WriteTimeout: 2 * time.Minute, MaxHeaderBytes: 16 << 10,
		TLSConfig: &tls.Config{Certificates: []tls.Certificate{pair}, MinVersion: tls.VersionTLS12},
	}
	server.Protocols = new(http.Protocols)
	server.Protocols.SetHTTP1(true)
	stop := context.AfterFunc(ctx, func() { _ = server.Close() })
	defer stop()
	fmt.Fprintln(log, "Excel pane", info.Origin+"/pane.html")
	fmt.Fprintln(log, "Pairing code", pool.pair)
	err = server.ServeTLS(listener, "", "")
	if errors.Is(err, http.ErrServerClosed) && ctx.Err() != nil {
		return nil
	}
	return err
}

func writeConnection(path string, info connection) (func(), error) {
	file, err := os.OpenFile(path, os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o600)
	if err != nil {
		return nil, err
	}
	fileInfo, err := file.Stat()
	if err != nil {
		file.Close()
		return nil, err
	}
	remove := func() {
		if current, err := os.Lstat(path); err == nil && os.SameFile(fileInfo, current) {
			_ = os.Remove(path)
		}
	}
	if err := errors.Join(json.NewEncoder(file).Encode(info), file.Close()); err != nil {
		remove()
		return nil, err
	}
	return remove, nil
}

func (s *service) handler() http.Handler {
	mux := http.NewServeMux()
	for _, name := range assetFiles {
		mux.HandleFunc("GET /"+name, func(w http.ResponseWriter, r *http.Request) {
			http.ServeFileFS(w, r, s.assets, name)
		})
	}
	mux.HandleFunc("GET /bridge", s.workbooks.connect)
	mux.HandleFunc("POST /v1/version", s.version)
	mux.HandleFunc("POST /v1/snapshot", s.snapshot)
	mux.HandleFunc("POST /v1/patch", s.patch)
	return http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		if "https://"+r.Host != s.workbooks.origin {
			http.Error(w, "Use the local companion address", http.StatusForbidden)
			return
		}
		w.Header().Set("Cache-Control", "no-store")
		w.Header().Set("X-Content-Type-Options", "nosniff")
		if strings.HasPrefix(r.URL.Path, "/v1/") {
			w.Header().Set("Content-Type", "application/x-ndjson")
			if subtle.ConstantTimeCompare([]byte(r.Header.Get("Authorization")), []byte("Bearer "+s.token)) != 1 {
				w.WriteHeader(http.StatusUnauthorized)
				replyError(w, fmt.Errorf("invalid companion connection file"))
				return
			}
		}
		mux.ServeHTTP(w, r)
	})
}

func (s *service) version(w http.ResponseWriter, r *http.Request) {
	var request snapshotRequest
	if err := decodeRequest(w, r, &request, 4096); err != nil {
		replyError(w, err)
		return
	}
	p, err := s.workbooks.lookup(request.Workbook)
	if err != nil {
		replyError(w, err)
		return
	}
	version := p.version()
	_ = json.NewEncoder(w).Encode(frame{Type: "done", Binding: version.Binding, Revision: version.Revision})
}

func (s *service) snapshot(w http.ResponseWriter, r *http.Request) {
	var request snapshotRequest
	if err := decodeRequest(w, r, &request, 64<<10); err != nil {
		replyError(w, err)
		return
	}
	if len(request.Tables) == 0 || len(request.Tables) > 64 {
		replyError(w, fmt.Errorf("a live snapshot needs 1 to 64 tables"))
		return
	}
	s.run(w, r, request.Workbook, command{Type: "snapshot", Tables: request.Tables})
}

func (s *service) patch(w http.ResponseWriter, r *http.Request) {
	var request data.LivePatch
	if err := decodeRequest(w, r, &request, data.MaxLivePatchBytes); err != nil {
		replyError(w, err)
		return
	}
	width := len(request.Headers)
	if len(request.Keys) == 0 || len(request.Keys) >= width || len(request.Rows) == 0 ||
		len(request.Rows) > data.MaxLivePatchCells/width {
		replyError(w, fmt.Errorf("a live patch needs keys and data columns within the %d-cell limit", data.MaxLivePatchCells))
		return
	}
	for _, row := range request.Rows {
		if len(row) != width {
			replyError(w, fmt.Errorf("live patch row width differs from the headers"))
			return
		}
	}
	s.run(w, r, request.Workbook, command{Type: "patch", Patch: &request})
}

func (s *service) run(w http.ResponseWriter, r *http.Request, workbook string, request command) {
	encoder := json.NewEncoder(w)
	stream := http.NewResponseController(w)
	result, err := s.workbooks.run(r.Context(), workbook, request, func(message frame) error {
		if err := encoder.Encode(message); err != nil {
			return err
		}
		return stream.Flush()
	})
	if err != nil {
		replyError(w, err)
		return
	}
	_ = encoder.Encode(result)
}

func decodeRequest(w http.ResponseWriter, r *http.Request, target any, limit int64) error {
	decoder := json.NewDecoder(http.MaxBytesReader(w, r.Body, limit))
	decoder.DisallowUnknownFields()
	decoder.UseNumber()
	if err := decoder.Decode(target); err != nil {
		return fmt.Errorf("invalid companion request: %w", err)
	}
	if err := decoder.Decode(new(json.RawMessage)); !errors.Is(err, io.EOF) {
		return fmt.Errorf("companion request requires one JSON object")
	}
	return nil
}

func replyError(w http.ResponseWriter, err error) {
	_ = json.NewEncoder(w).Encode(frame{Type: "error", Message: err.Error()})
}

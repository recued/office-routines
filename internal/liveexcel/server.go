package liveexcel

import (
	"bytes"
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
	"path/filepath"
	"strconv"
	"strings"
	"time"

	"officeroutines/internal/appconfig"
	"officeroutines/internal/data"
	"officeroutines/internal/officecmd"
	"officeroutines/internal/ooxml"
	"officeroutines/internal/publish"
	"officeroutines/internal/recipes"
)

const DefaultPort = 8765

// Preserve the connection file format issued to existing clients.
const connectionKind = "officeroutines-excel-connection"

type ServeOptions struct {
	Port            int
	Transport       string
	Certificate     string
	PrivateKey      string
	Assets          string
	ConnectionFile  string
	EnrollmentFile  string
	Workbooks       string
	RecipeDirectory string
	HidePairingCode bool
	WorkbookJob     func(context.Context, string, json.RawMessage) (any, error)
	DocumentJob     func(context.Context, ooxml.App, string, json.RawMessage) (any, error)
	OpenDesktop     func(context.Context) error
}

type connection struct {
	Kind        string `json:"kind,omitempty"`
	Origin      string `json:"origin"`
	Token       string `json:"token"`
	Certificate string `json:"certificate,omitempty"`
}

type service struct {
	workbooks *hub
	host      string
	token     string
	assets    fs.FS
}

type snapshotRequest struct {
	Workbook string   `json:"workbook"`
	Tables   []string `json:"tables,omitempty"`
}

var assetFiles = []string{"pane.html", "pane.css", "pane.js", "excel.js", "recipes.js", "workbook-jobs.js", "amount-review.js",
	"document-pane.js", "document-text.js", "office-commands.js", "office-export.js", "recipe-prompt.js"}

func serveTransport(options ServeOptions) (string, *tls.Config, string, error) {
	scheme := options.Transport
	hasTLSFiles := options.Certificate != "" || options.PrivateKey != ""
	if scheme == "" {
		scheme = "http"
		if hasTLSFiles {
			scheme = "https"
		}
	}
	switch scheme {
	case "http":
		if hasTLSFiles {
			return "", nil, "", fmt.Errorf("HTTP mode does not take TLS files")
		}
		return scheme, nil, "", nil
	case "https":
		if options.Certificate == "" || options.PrivateKey == "" {
			return "", nil, "", fmt.Errorf("HTTPS requires both a localhost certificate and key")
		}
	default:
		return "", nil, "", fmt.Errorf("choose http or https for the loopback transport")
	}
	pem, err := os.ReadFile(options.Certificate)
	if err != nil {
		return "", nil, "", err
	}
	key, err := os.ReadFile(options.PrivateKey)
	if err != nil {
		return "", nil, "", err
	}
	pair, err := tls.X509KeyPair(pem, key)
	if err != nil {
		return "", nil, "", err
	}
	if err := pair.Leaf.VerifyHostname("localhost"); err != nil {
		return "", nil, "", err
	}
	return scheme, &tls.Config{Certificates: []tls.Certificate{pair}, MinVersion: tls.VersionTLS12}, string(pem), nil
}

// Serve hosts the task pane, browser connection, and authenticated control
// routes on loopback. The connection file belongs to this instance.
func Serve(ctx context.Context, options ServeOptions, log io.Writer) error {
	if options.Port < 0 || options.Port > 65535 || options.ConnectionFile == "" || options.Assets == "" {
		return fmt.Errorf("a valid port, connection file, and built add-in folder are required")
	}
	scheme, tlsConfig, certificate, err := serveTransport(options)
	if err != nil {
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
	listeners, port, err := listenLoopback(options.Port)
	if err != nil {
		return err
	}
	for _, listener := range listeners {
		defer listener.Close()
	}
	host := "localhost:" + strconv.Itoa(port)
	info := connection{Kind: connectionKind, Origin: scheme + "://" + host, Token: rand.Text() + rand.Text(), Certificate: certificate}
	remove, err := writeConnection(options.ConnectionFile, info)
	if err != nil {
		return err
	}
	defer remove()
	enrollment, err := loadWorkbookEnrollment(options)
	if err != nil {
		return err
	}
	library, err := recipes.Open(options.RecipeDirectory)
	if err != nil {
		return err
	}
	ctx, cancel := context.WithCancel(ctx)
	defer cancel()
	picker := appconfig.Env("MAC_PICKER")
	if !filepath.IsAbs(picker) {
		picker = ""
	}
	pool := newHub(ctx, info.Origin, rand.Text(), enrollment, library, picker)
	pool.workbookJob = options.WorkbookJob
	pool.documentJob = options.DocumentJob
	pool.openDesktop = options.OpenDesktop
	api := &service{workbooks: pool, host: host, token: info.Token, assets: assets}
	server := &http.Server{
		Handler: api.handler(), ReadHeaderTimeout: 5 * time.Second, ReadTimeout: 10 * time.Second,
		IdleTimeout: 30 * time.Second, WriteTimeout: 2 * time.Minute, MaxHeaderBytes: 16 << 10,
		TLSConfig: tlsConfig,
	}
	server.Protocols = new(http.Protocols)
	server.Protocols.SetHTTP1(true)
	stop := context.AfterFunc(ctx, func() { _ = server.Close() })
	defer stop()
	fmt.Fprintln(log, "Excel pane", info.Origin+"/pane.html")
	if !options.HidePairingCode {
		fmt.Fprintln(log, "Pairing code", pool.pairingCode())
	}
	served := make(chan error, len(listeners))
	for _, listener := range listeners {
		go func() {
			if tlsConfig != nil {
				served <- server.ServeTLS(listener, "", "")
			} else {
				served <- server.Serve(listener)
			}
		}()
	}
	err = <-served
	shutdown := ctx.Err() != nil
	cancel()
	_ = server.Close()
	for i := 1; i < len(listeners); i++ {
		<-served
	}
	if errors.Is(err, http.ErrServerClosed) && shutdown {
		return nil
	}
	return err
}

// Reserve both localhost addresses before creating connection state or
// advertising a pane URL. Both listeners share the same service and port.
func listenLoopback(port int) ([]*net.TCPListener, int, error) {
	v4, err := net.ListenTCP("tcp4", &net.TCPAddr{IP: net.IPv4(127, 0, 0, 1), Port: port})
	if err != nil {
		return nil, 0, fmt.Errorf("reserve companion IPv4 loopback: %w", err)
	}
	port = v4.Addr().(*net.TCPAddr).Port
	v6, err := net.ListenTCP("tcp6", &net.TCPAddr{IP: net.IPv6loopback, Port: port})
	if err != nil {
		_ = v4.Close()
		return nil, 0, fmt.Errorf("reserve companion IPv6 loopback: %w", err)
	}
	return []*net.TCPListener{v4, v6}, port, nil
}

func writeConnection(path string, info connection) (func(), error) {
	previous, old, err := appconfig.ReadPrivateFile(path, 128<<10)
	switch {
	case err == nil:
		var record connection
		decoder := json.NewDecoder(bytes.NewReader(previous))
		decoder.DisallowUnknownFields()
		if decoder.Decode(&record) != nil || decoder.Decode(new(any)) != io.EOF || record.Origin != info.Origin ||
			!record.validKind() || len(record.Token) < 26 ||
			!record.matchesTransport() {
			return nil, fmt.Errorf("the existing connection file belongs to a different service or origin")
		}
	case !errors.Is(err, os.ErrNotExist):
		return nil, err
	}
	file, err := appconfig.CreatePrivateTemp(filepath.Dir(path), ".ofrt-connection-")
	if err != nil {
		return nil, err
	}
	defer os.Remove(file.Name())
	fileInfo, err := file.Stat()
	if err != nil {
		file.Close()
		return nil, err
	}
	if err := errors.Join(json.NewEncoder(file).Encode(info), file.Close()); err != nil {
		return nil, err
	}
	if old == nil {
		if err := publish.MoveNew(file.Name(), path); err != nil {
			return nil, err
		}
	} else {
		// Serve holds the listener for this origin before publishing its connection.
		current, err := os.Lstat(path)
		if err != nil || !os.SameFile(old, current) {
			return nil, fmt.Errorf("the previous connection file changed during startup")
		}
		if err := os.Rename(file.Name(), path); err != nil {
			return nil, err
		}
	}
	return func() {
		if current, err := os.Lstat(path); err == nil && os.SameFile(fileInfo, current) {
			_ = os.Remove(path)
		}
	}, nil
}

func (info connection) validKind() bool {
	switch info.Kind {
	case connectionKind, "officerelay-excel-connection", "":
		return true
	}
	return false
}

func (info connection) matchesTransport() bool {
	return strings.HasPrefix(info.Origin, "http://") && info.Certificate == "" ||
		strings.HasPrefix(info.Origin, "https://") && strings.Contains(info.Certificate, "-----BEGIN CERTIFICATE-----")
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
	mux.HandleFunc("POST /v1/document-text", s.documentText)
	mux.HandleFunc("POST /v1/office", s.office)
	mux.HandleFunc("POST /v1/office-run", s.officeRun)
	mux.HandleFunc("POST /v1/live-documents", s.liveDocuments)
	mux.HandleFunc("POST /v1/task-panes", s.taskPanes)
	mux.HandleFunc("POST /v1/office-export", s.officeExport)
	mux.HandleFunc("POST /v1/pairing-code", func(w http.ResponseWriter, r *http.Request) {
		_ = json.NewEncoder(w).Encode(frame{Type: "done", PairingCode: s.workbooks.pairingCode()})
	})
	mux.HandleFunc("POST /v1/forget-excel", func(w http.ResponseWriter, r *http.Request) {
		code, err := s.workbooks.forgetEnrollment()
		if err != nil {
			replyError(w, err)
			return
		}
		_ = json.NewEncoder(w).Encode(frame{Type: "done", PairingCode: code})
	})
	return http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		if r.Host != s.host {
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
	if (request.PreviewRecipe != "" || request.PreviewID != "") &&
		(!data.ValidPreviewID(request.PreviewRecipe) || (request.Preview && request.PreviewID != "") ||
			(!request.Preview && !data.ValidPreviewID(request.PreviewID))) {
		replyError(w, fmt.Errorf("invalid recipe preview settings"))
		return
	}
	if err := request.ValidateSums(); err != nil {
		replyError(w, err)
		return
	}
	if request.Selection != nil {
		if err := request.Selection.Validate(); err != nil {
			replyError(w, err)
			return
		}
	}
	if len(request.Rows) == 0 && (request.Selection != nil || len(request.SumSpecs()) != 0) {
		if request.Table != "" || len(request.Headers)+len(request.Keys)+len(request.Mask) != 0 || request.RecipeDateSystem != nil {
			replyError(w, fmt.Errorf("include table rows to use table edit settings"))
			return
		}
		s.run(w, r, request.Workbook, command{Type: "patch", Patch: &request})
		return
	}
	width := len(request.Headers)
	if len(request.Keys) == 0 || len(request.Keys) >= width || len(request.Rows) == 0 ||
		len(request.Rows) > data.MaxLivePatchCells/width {
		replyError(w, fmt.Errorf("a live patch needs keys and data columns within the %d-cell limit", data.MaxLivePatchCells))
		return
	}
	if request.Mask != nil && len(request.Mask) != len(request.Rows) {
		replyError(w, fmt.Errorf("live patch mask differs from the rows"))
		return
	}
	for index, row := range request.Rows {
		if len(row) != width {
			replyError(w, fmt.Errorf("live patch row width differs from the headers"))
			return
		}
		if request.Mask != nil && len(request.Mask[index]) != width {
			replyError(w, fmt.Errorf("live patch mask differs from the headers"))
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
	message := frame{Type: "error", Message: err.Error(), Uncertain: WriteUnconfirmed(err)}
	// A transaction that was undone keeps its failed step across the wire.
	var undone *officecmd.Undone
	if !message.Uncertain && errors.As(err, &undone) {
		message.Code, message.FailedStep = "rolled_back", undone.Step
	}
	_ = json.NewEncoder(w).Encode(message)
}

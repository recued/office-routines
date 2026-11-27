package jobmcp

import (
	"context"
	"crypto/sha256"
	"crypto/subtle"
	"crypto/tls"
	"encoding/hex"
	"errors"
	"fmt"
	"io"
	"net"
	"net/http"
	"strings"
	"time"

	"github.com/modelcontextprotocol/go-sdk/mcp"

	"officeroutines/internal/appconfig"
)

type HTTPOptions struct {
	Listen       string
	TokenFile    string
	Certificate  string
	PrivateKey   string
	PrivateHTTPS string
	Endpoint     string
}

// ServeHTTP exposes the same job server over authenticated Streamable HTTP.
func ServeHTTP(ctx context.Context, server *mcp.Server, options HTTPOptions, log io.Writer) error {
	host, port, err := net.SplitHostPort(options.Listen)
	if err != nil || host == "" || port == "" {
		return errors.New("--listen requires an explicit host and port")
	}
	address, err := net.ResolveTCPAddr("tcp", options.Listen)
	if err != nil {
		return fmt.Errorf("resolve MCP listener: %w", err)
	}
	settings, err := httpMCPSettings(options, address.IP.IsLoopback())
	if err != nil {
		return err
	}
	httpServer := &http.Server{
		Handler:           httpMCPHandler(server, sha256.Sum256([]byte(settings.token))),
		ReadHeaderTimeout: 5 * time.Second,
		ReadTimeout:       15 * time.Second,
		IdleTimeout:       60 * time.Second,
		MaxHeaderBytes:    16 << 10,
		TLSConfig:         settings.tls,
	}
	scheme := "http"
	if settings.tls != nil {
		scheme = "https"
	}
	listener, err := net.ListenTCP("tcp", address)
	if err != nil {
		return fmt.Errorf("listen for HTTP MCP: %w", err)
	}
	defer listener.Close()
	fmt.Fprintf(log, "OfficeRoutines MCP listening at %s://%s/mcp\n", scheme, listener.Addr())
	if settings.setupFile != "" {
		fmt.Fprintf(log, "MCP setup file: %s\n", settings.setupFile)
	}
	result := make(chan error, 1)
	go func() {
		if httpServer.TLSConfig != nil {
			result <- httpServer.ServeTLS(listener, "", "")
		} else {
			result <- httpServer.Serve(listener)
		}
	}()
	select {
	case err := <-result:
		return err
	case <-ctx.Done():
	}
	drain, cancel := context.WithTimeout(context.Background(), 10*time.Second)
	defer cancel()
	if err := httpServer.Shutdown(drain); err != nil {
		return errors.Join(err, httpServer.Close())
	}
	if err := <-result; !errors.Is(err, http.ErrServerClosed) {
		return err
	}
	return nil
}

type mcpHTTPSettings struct {
	token     string
	tls       *tls.Config
	setupFile string
}

func httpMCPSettings(options HTTPOptions, loopback bool) (mcpHTTPSettings, error) {
	var settings mcpHTTPSettings
	if options.PrivateHTTPS != "" {
		if options.TokenFile != "" || options.Certificate != "" || options.PrivateKey != "" {
			return settings, errors.New("--private-https cannot be combined with --token-file, --cert, or --key")
		}
		return privateMCPSettings(options.PrivateHTTPS, options.Endpoint)
	}
	if options.Endpoint != "" {
		return settings, errors.New("--endpoint requires --private-https")
	}
	if options.TokenFile == "" {
		return settings, errors.New("--listen requires --token-file or --private-https")
	}
	if (options.Certificate == "") != (options.PrivateKey == "") {
		return settings, errors.New("--cert and --key must be supplied together")
	}
	if options.Certificate == "" && !loopback {
		return settings, errors.New("non-loopback MCP listeners require TLS with --private-https or --cert and --key")
	}
	content, _, err := appconfig.ReadPrivateFile(options.TokenFile, 128)
	if err != nil {
		return settings, fmt.Errorf("read HTTP MCP token: %w", err)
	}
	settings.token = strings.TrimSpace(string(content))
	if decoded, err := hex.DecodeString(settings.token); err != nil || len(decoded) != 32 {
		return settings, errors.New("--token-file must contain a 32-byte hex token, for example from openssl rand -hex 32")
	}
	if options.Certificate != "" {
		pair, err := tls.LoadX509KeyPair(options.Certificate, options.PrivateKey)
		if err != nil {
			return settings, fmt.Errorf("load HTTP MCP TLS key pair: %w", err)
		}
		settings.tls = &tls.Config{MinVersion: tls.VersionTLS12, Certificates: []tls.Certificate{pair}}
	}
	return settings, nil
}

func httpMCPHandler(server *mcp.Server, tokenHash [sha256.Size]byte) http.Handler {
	stream := mcp.NewStreamableHTTPHandler(func(*http.Request) *mcp.Server { return server }, &mcp.StreamableHTTPOptions{
		Stateless:    true,
		JSONResponse: true,
	})
	mux := http.NewServeMux()
	mux.HandleFunc("/mcp", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Cache-Control", "no-store")
		// This endpoint accepts server-to-server clients. Browser origins,
		// including opaque origins, have no access to its tools.
		if len(r.Header.Values("Origin")) != 0 {
			http.Error(w, "browser origins are forbidden", http.StatusForbidden)
			return
		}
		auth := strings.Fields(r.Header.Get("Authorization"))
		if len(auth) == 2 && strings.EqualFold(auth[0], "Bearer") {
			presented := sha256.Sum256([]byte(auth[1]))
			if subtle.ConstantTimeCompare(presented[:], tokenHash[:]) == 1 {
				stream.ServeHTTP(w, r)
				return
			}
		}
		w.Header().Set("WWW-Authenticate", `Bearer realm="OfficeRoutines"`)
		http.Error(w, "valid MCP bearer token required", http.StatusUnauthorized)
	})
	return mux
}

package liveexcel

import (
	"bytes"
	"context"
	"crypto/tls"
	"crypto/x509"
	"encoding/json"
	"errors"
	"fmt"
	"net"
	"net/http"
	"net/url"
	"os"
	"sync"
	"time"

	"officerelay/internal/data"
)

type Client struct {
	path string
	once sync.Once
	err  error
	info connection
	http *http.Client
}

// NewClient reads the connection file on the first live operation of a job.
// A new job can use a restarted companion without restarting the MCP server.
func NewClient(path string) *Client {
	return &Client{path: path}
}

func (c *Client) Close() {
	if c.http != nil {
		c.http.CloseIdleConnections()
	}
}

func (c *Client) configure() error {
	payload, err := os.ReadFile(c.path)
	if err != nil {
		return err
	}
	var info connection
	if err := json.Unmarshal(payload, &info); err != nil {
		return fmt.Errorf("decode Excel connection: %w", err)
	}
	u, err := url.Parse(info.Origin)
	if err != nil || u.Scheme != "https" || u.Hostname() != "localhost" || u.Port() == "" ||
		u.User != nil || u.Path != "" || u.RawQuery != "" || u.Fragment != "" || info.Token == "" {
		return fmt.Errorf("Excel connection must point to a local HTTPS companion")
	}
	certs := x509.NewCertPool()
	if !certs.AppendCertsFromPEM([]byte(info.Certificate)) {
		return fmt.Errorf("Excel connection has no valid certificate")
	}
	transport := &http.Transport{
		TLSClientConfig: &tls.Config{RootCAs: certs, MinVersion: tls.VersionTLS12},
		DialContext: func(ctx context.Context, network, _ string) (net.Conn, error) {
			return (&net.Dialer{}).DialContext(ctx, network, "127.0.0.1:"+u.Port())
		},
		IdleConnTimeout: 30 * time.Second, TLSHandshakeTimeout: 5 * time.Second,
	}
	c.info, c.http = info, &http.Client{
		Transport: transport, Timeout: 2 * time.Minute,
		CheckRedirect: func(*http.Request, []*http.Request) error { return http.ErrUseLastResponse },
	}
	return nil
}

func (c *Client) Version(ctx context.Context, workbook string) (data.LiveVersion, error) {
	result, err := c.call(ctx, "version", snapshotRequest{Workbook: workbook}, nil)
	return data.LiveVersion{Binding: result.Binding, Revision: result.Revision}, err
}

func (c *Client) Capture(ctx context.Context, workbook string, tables []string, receive func(data.LiveBatch) error) (data.LiveCapture, error) {
	result, err := c.call(ctx, "snapshot", snapshotRequest{Workbook: workbook, Tables: tables}, receive)
	return data.LiveCapture{Version: data.LiveVersion{Binding: result.Binding, Revision: result.Revision}, Syncs: result.Syncs}, err
}

func (c *Client) Patch(ctx context.Context, patch data.LivePatch) (data.LiveWrite, error) {
	result, err := c.call(ctx, "patch", patch, nil)
	return data.LiveWrite{
		Workbook: patch.Workbook, Table: patch.Table,
		Version: data.LiveVersion{Binding: result.Binding, Revision: result.Revision},
		Rows:    result.Rows, Cells: result.Cells, Syncs: result.Syncs,
	}, err
}

func (c *Client) call(ctx context.Context, op string, args any, receive func(data.LiveBatch) error) (frame, error) {
	c.once.Do(func() { c.err = c.configure() })
	if c.err != nil {
		return frame{}, c.err
	}
	var payload bytes.Buffer
	if err := json.NewEncoder(&payload).Encode(args); err != nil {
		return frame{}, err
	}
	req, err := http.NewRequestWithContext(ctx, "POST", c.info.Origin+"/v1/"+op, &payload)
	if err != nil {
		return frame{}, err
	}
	req.Header.Set("Authorization", "Bearer "+c.info.Token)
	req.Header.Set("Content-Type", "application/json")
	response, err := c.http.Do(req)
	if err != nil {
		if op == "patch" {
			return frame{}, fmt.Errorf("live write outcome could not be verified; inspect the table before retrying: %w", err)
		}
		return frame{}, fmt.Errorf("Excel companion: %w", err)
	}
	defer response.Body.Close()
	decoder := json.NewDecoder(response.Body)
	for {
		var message frame
		if err := decoder.Decode(&message); err != nil {
			if op == "patch" {
				return frame{}, fmt.Errorf("live write outcome could not be verified; inspect the table before retrying: %w", err)
			}
			return frame{}, fmt.Errorf("incomplete companion reply: %w", err)
		}
		switch message.Type {
		case "done":
			if response.StatusCode == http.StatusOK && message.Binding != "" {
				return message, nil
			}
		case "batch":
			if receive != nil && message.Batch != nil && response.StatusCode == http.StatusOK {
				if err := receive(*message.Batch); err != nil {
					return frame{}, err
				}
				continue
			}
		case "error":
			return frame{}, errors.New(message.Message)
		}
		return frame{}, fmt.Errorf("invalid companion reply for %s", op)
	}
}

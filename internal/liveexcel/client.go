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
	"strconv"
	"sync"
	"time"

	"officeroutines/internal/appconfig"
	"officeroutines/internal/data"
	"officeroutines/internal/officecmd"
)

type Client struct {
	path string
	once sync.Once
	err  error
	info connection
	http *http.Client
	// stream carries exports, which outlast the usual request timeout.
	stream *http.Client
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
	payload, _, err := appconfig.ReadPrivateFile(c.path, 128<<10)
	if err != nil {
		return err
	}
	var info connection
	if err := json.Unmarshal(payload, &info); err != nil {
		return fmt.Errorf("decode Excel connection: %w", err)
	}
	u, err := url.Parse(info.Origin)
	if err != nil || u.Hostname() != "localhost" || u.User != nil || info.Token == "" || !info.validKind() {
		return fmt.Errorf("the connection file must point to a local OfficeRoutines companion")
	}
	port, err := strconv.Atoi(u.Port())
	if err != nil || port < 1 || port > 65535 ||
		info.Origin != u.Scheme+"://localhost:"+u.Port() || !info.matchesTransport() {
		return fmt.Errorf("the connection file must specify a valid local HTTP or HTTPS origin")
	}
	transport := &http.Transport{
		DialContext: func(ctx context.Context, network, _ string) (net.Conn, error) {
			return (&net.Dialer{}).DialContext(ctx, network, "127.0.0.1:"+u.Port())
		},
		IdleConnTimeout: 30 * time.Second, TLSHandshakeTimeout: 5 * time.Second,
	}
	if u.Scheme == "https" {
		certs := x509.NewCertPool()
		if !certs.AppendCertsFromPEM([]byte(info.Certificate)) {
			return fmt.Errorf("the HTTPS connection file has no valid certificate")
		}
		transport.TLSClientConfig = &tls.Config{RootCAs: certs, MinVersion: tls.VersionTLS12}
	}
	c.info, c.http = info, &http.Client{
		Transport: transport, Timeout: 2 * time.Minute,
		CheckRedirect: func(*http.Request, []*http.Request) error { return http.ErrUseLastResponse },
	}
	// An export streams for as long as Office takes to hand the file over.
	c.stream = &http.Client{Transport: transport, Timeout: exportTimeout + time.Minute, CheckRedirect: c.http.CheckRedirect}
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
		Rows:    result.Rows, Cells: result.Cells, Syncs: result.Syncs, Selection: result.Selection, Sum: result.Sum, Sums: result.Sums,
		EditPreview: result.EditPreview, PreviewID: result.PreviewID,
	}, err
}

func (c *Client) PairingCode(ctx context.Context) (string, error) {
	message, err := c.call(ctx, "pairing-code", nil, nil)
	return message.PairingCode, err
}

func (c *Client) ForgetExcel(ctx context.Context) (string, error) {
	message, err := c.call(ctx, "forget-excel", nil, nil)
	return message.PairingCode, err
}

func (c *Client) call(ctx context.Context, op string, args any, receive func(data.LiveBatch) error) (frame, error) {
	if receive == nil {
		return c.exchange(ctx, op, args, nil)
	}
	return c.exchange(ctx, op, args, func(message frame) error {
		if message.Type != "batch" || message.Batch == nil {
			return fmt.Errorf("unexpected %s frame from the companion", message.Type)
		}
		return receive(*message.Batch)
	})
}

// exchange posts one request and reads the companion's frames: each streamed
// batch or export frame goes to stream, and the reply is the done frame.
func (c *Client) exchange(ctx context.Context, op string, args any, stream func(frame) error) (frame, error) {
	patch, writing := args.(data.LivePatch)
	writing = writing && !patch.Preview
	if text, ok := args.(textRequest); ok {
		writing = !text.Preview
	}
	if office, ok := args.(officeRequest); ok {
		writing = office.Save || !officecmd.ReadOnly(office.Commands)
	}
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
	client := c.http
	if op == "office-export" {
		client = c.stream
	}
	response, err := client.Do(req)
	if err != nil {
		if writing {
			return frame{}, unconfirmedReply(err)
		}
		return frame{}, fmt.Errorf("Excel companion: %w", err)
	}
	defer response.Body.Close()
	decoder := json.NewDecoder(response.Body)
	for {
		var message frame
		if err := decoder.Decode(&message); err != nil {
			if writing {
				return frame{}, unconfirmedReply(err)
			}
			return frame{}, fmt.Errorf("incomplete companion reply: %w", err)
		}
		switch message.Type {
		case "done":
			var valid bool
			switch op {
			case "pairing-code", "forget-excel":
				valid = message.PairingCode != ""
			case "office-run":
				valid = message.BatchReceipt != nil
			case "live-documents":
				valid = message.LiveDocuments != nil
			case "task-panes":
				valid = message.TaskPanes != nil
			case "office-export":
				valid = message.Export != nil
			default:
				valid = message.Binding != ""
			}
			if response.StatusCode == http.StatusOK && valid {
				return message, nil
			}
		case "batch", "export":
			if stream != nil && response.StatusCode == http.StatusOK {
				if err := stream(message); err != nil {
					return frame{}, err
				}
				continue
			}
		case "error":
			if writing && message.Uncertain {
				return frame{}, &unverifiedWrite{cause: errors.New(message.Message)}
			}
			if message.Code == "rolled_back" {
				return frame{}, &officecmd.Undone{Step: message.FailedStep, Err: errors.New(message.Message)}
			}
			return frame{}, errors.New(message.Message)
		}
		err := fmt.Errorf("invalid companion reply for %s", op)
		if writing {
			return frame{}, unconfirmedReply(err)
		}
		return frame{}, err
	}
}

func unconfirmedReply(err error) error {
	return &unverifiedWrite{cause: fmt.Errorf("live write outcome could not be verified. Inspect the document before retrying: %w", err)}
}

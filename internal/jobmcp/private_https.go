package jobmcp

import (
	"bytes"
	"crypto/ecdsa"
	"crypto/elliptic"
	"crypto/rand"
	"crypto/tls"
	"crypto/x509"
	"crypto/x509/pkix"
	"encoding/hex"
	"encoding/json"
	"encoding/pem"
	"errors"
	"fmt"
	"math/big"
	"net"
	"net/url"
	"os"
	"path/filepath"
	"strings"
	"sync"
	"time"

	"officeroutines/internal/appconfig"
	"officeroutines/internal/publish"
)

const (
	privateProfileFile = "profile.json"
	mcpSetupFile       = "office-routines-mcp.json"
)

type mcpSetup struct {
	Format   string `json:"format"`
	Endpoint string `json:"endpoint"`
	Token    string `json:"bearer_token"`
	CA       string `json:"ca_pem"`
}

type privateMCPProfile struct {
	mcpSetup
	CAKey string `json:"ca_key"`
}

func privateMCPSettings(directory, endpoint string) (mcpHTTPSettings, error) {
	var settings mcpHTTPSettings
	parsed, err := url.Parse(endpoint)
	if err != nil || len(endpoint) > 2048 || parsed.Scheme != "https" || parsed.Hostname() == "" ||
		parsed.Path != "/mcp" || parsed.EscapedPath() != "/mcp" ||
		parsed.User != nil || parsed.ForceQuery || parsed.RawQuery != "" ||
		strings.Contains(endpoint, "#") {
		return settings, errors.New("--private-https requires --endpoint https://host:port/mcp")
	}
	directory, err = filepath.Abs(directory)
	if err != nil {
		return settings, err
	}
	if _, err := os.Lstat(directory); errors.Is(err, os.ErrNotExist) {
		if err := createPrivateMCPProfile(directory, parsed.String()); err != nil {
			return settings, fmt.Errorf("create private MCP profile: %w", err)
		}
	}
	if err := appconfig.CheckPrivateDirectory(directory); err != nil {
		return settings, err
	}
	data, _, err := appconfig.ReadPrivateFile(filepath.Join(directory, privateProfileFile), 8<<10)
	if err != nil {
		return settings, fmt.Errorf("read private MCP profile: %w", err)
	}
	var profile privateMCPProfile
	if err := json.Unmarshal(data, &profile); err != nil || profile.Format != "officeroutines-mcp-v1" {
		return settings, errors.New("invalid private MCP profile")
	}
	if profile.Endpoint != parsed.String() {
		return settings, errors.New("--endpoint differs from the saved MCP URL. Use the saved URL or a new profile directory")
	}
	if token, err := hex.DecodeString(profile.Token); err != nil || len(token) != 32 {
		return settings, errors.New("invalid bearer token in private MCP profile")
	}
	root, err := tls.X509KeyPair([]byte(profile.CA), []byte(profile.CAKey))
	if err != nil || !root.Leaf.IsCA {
		return settings, errors.New("invalid CA in private MCP profile")
	}
	now := time.Now()
	certificate, err := issueMCPServerCertificate(root, parsed.Hostname(), now)
	if err != nil {
		return settings, err
	}
	// Keep each issued leaf immutable for concurrent TLS handshakes. The
	// profile's CA and its exported trust material survive leaf renewal.
	var mu sync.Mutex
	renewAt := now.Add(certificate.Leaf.NotAfter.Sub(now) * 2 / 3)
	settings.tls = &tls.Config{
		MinVersion: tls.VersionTLS12,
		GetCertificate: func(*tls.ClientHelloInfo) (*tls.Certificate, error) {
			mu.Lock()
			defer mu.Unlock()
			now := time.Now()
			if !now.Before(renewAt) {
				next, err := issueMCPServerCertificate(root, parsed.Hostname(), now)
				if err != nil {
					return nil, err
				}
				certificate = next
				renewAt = now.Add(certificate.Leaf.NotAfter.Sub(now) * 2 / 3)
			}
			return certificate, nil
		},
	}
	settings.token = profile.Token
	settings.setupFile = filepath.Join(directory, mcpSetupFile)
	if err := ensureMCPSetupFile(settings.setupFile, profile.mcpSetup); err != nil {
		return mcpHTTPSettings{}, fmt.Errorf("export MCP setup file: %w", err)
	}
	return settings, nil
}

func ensureMCPSetupFile(path string, setup mcpSetup) error {
	data, err := json.MarshalIndent(setup, "", "  ")
	if err != nil {
		return err
	}
	data = append(data, '\n')
	current, _, err := appconfig.ReadPrivateFile(path, 16<<10)
	if err == nil {
		if bytes.Equal(current, data) {
			return nil
		}
		return errors.New("the setup file differs from the saved profile")
	}
	if !errors.Is(err, os.ErrNotExist) {
		return err
	}
	file, err := appconfig.CreatePrivateTemp(filepath.Dir(path), ".mcp-setup-")
	if err != nil {
		return err
	}
	defer os.Remove(file.Name())
	_, writeErr := file.Write(data)
	if err := errors.Join(writeErr, file.Close()); err != nil {
		return err
	}
	if err := publish.MoveNew(file.Name(), path); errors.Is(err, os.ErrExist) {
		// A concurrent listener recreated the file first.
		current, _, err := appconfig.ReadPrivateFile(path, 16<<10)
		if err != nil {
			return err
		}
		if !bytes.Equal(current, data) {
			return errors.New("the setup file differs from the saved profile")
		}
		return nil
	} else {
		return err
	}
}

func createPrivateMCPProfile(directory, endpoint string) error {
	key, err := ecdsa.GenerateKey(elliptic.P256(), rand.Reader)
	if err != nil {
		return err
	}
	now := time.Now()
	root := &x509.Certificate{
		Subject:   pkix.Name{CommonName: "OfficeRoutines MCP"},
		NotBefore: now.Add(-5 * time.Minute), NotAfter: now.AddDate(10, 0, 0),
		IsCA: true, BasicConstraintsValid: true, MaxPathLenZero: true,
		KeyUsage: x509.KeyUsageCertSign | x509.KeyUsageCRLSign,
	}
	der, err := signMCPCertificate(root, root, &key.PublicKey, key)
	if err != nil {
		return err
	}
	encodedKey, err := x509.MarshalPKCS8PrivateKey(key)
	if err != nil {
		return err
	}
	token := make([]byte, 32)
	rand.Read(token)
	profile := privateMCPProfile{
		mcpSetup: mcpSetup{
			Format: "officeroutines-mcp-v1", Endpoint: endpoint, Token: hex.EncodeToString(token),
			CA: string(pem.EncodeToMemory(&pem.Block{Type: "CERTIFICATE", Bytes: der})),
		},
		CAKey: string(pem.EncodeToMemory(&pem.Block{Type: "PRIVATE KEY", Bytes: encodedKey})),
	}
	if err := os.MkdirAll(filepath.Dir(directory), 0o700); err != nil {
		return err
	}
	stage, err := appconfig.MkdirPrivateTemp(filepath.Dir(directory), ".mcp-profile-")
	if err != nil {
		return err
	}
	defer os.RemoveAll(stage)
	encoded, err := json.Marshal(profile)
	if err != nil {
		return err
	}
	if err := os.WriteFile(filepath.Join(stage, privateProfileFile), encoded, 0o600); err != nil {
		return err
	}
	if err := publish.MoveNew(stage, directory); err != nil && !errors.Is(err, os.ErrExist) {
		return err
	}
	return nil
}

func issueMCPServerCertificate(root tls.Certificate, host string, now time.Time) (*tls.Certificate, error) {
	if now.Before(root.Leaf.NotBefore) || !now.Before(root.Leaf.NotAfter) {
		return nil, errors.New("the private MCP CA has expired or is not yet valid")
	}
	key, err := ecdsa.GenerateKey(elliptic.P256(), rand.Reader)
	if err != nil {
		return nil, err
	}
	notAfter := now.AddDate(0, 0, 30)
	if root.Leaf.NotAfter.Before(notAfter) {
		notAfter = root.Leaf.NotAfter
	}
	leaf := &x509.Certificate{
		NotBefore: now.Add(-5 * time.Minute), NotAfter: notAfter,
		BasicConstraintsValid: true,
		KeyUsage:              x509.KeyUsageDigitalSignature, ExtKeyUsage: []x509.ExtKeyUsage{x509.ExtKeyUsageServerAuth},
	}
	if ip := net.ParseIP(host); ip != nil {
		leaf.IPAddresses = []net.IP{ip}
	} else {
		leaf.DNSNames = []string{host}
	}
	der, err := signMCPCertificate(leaf, root.Leaf, &key.PublicKey, root.PrivateKey)
	if err != nil {
		return nil, err
	}
	parsed, err := x509.ParseCertificate(der)
	if err != nil {
		return nil, err
	}
	return &tls.Certificate{Certificate: [][]byte{der}, Leaf: parsed, PrivateKey: key}, nil
}

func signMCPCertificate(cert, issuer *x509.Certificate, public, key any) ([]byte, error) {
	serial, err := rand.Int(rand.Reader, new(big.Int).Lsh(big.NewInt(1), 128))
	if err != nil {
		return nil, err
	}
	cert.SerialNumber = serial
	return x509.CreateCertificate(rand.Reader, cert, issuer, public, key)
}

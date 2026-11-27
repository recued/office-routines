package main

import (
	"crypto/ecdsa"
	"crypto/elliptic"
	"crypto/rand"
	"crypto/tls"
	"crypto/x509"
	"crypto/x509/pkix"
	"encoding/pem"
	"errors"
	"flag"
	"fmt"
	"math/big"
	"os"
	"path/filepath"
	"runtime"
	"time"

	"officeroutines/internal/appconfig"
	"officeroutines/internal/publish"
)

func runLocalCertificate(args []string) int {
	flags := flag.NewFlagSet("ofrt job local-cert", flag.ContinueOnError)
	directory := flags.String("directory", "", "private directory for the localhost certificate and key")
	if err := flags.Parse(args); err != nil {
		if err == flag.ErrHelp {
			return 0
		}
		return 2
	}
	if flags.NArg() != 0 || *directory == "" {
		flags.Usage()
		return 2
	}
	return recipeResult(nil, ensureLocalCertificate(*directory))
}

func ensureLocalCertificate(directory string) error {
	if err := appconfig.CheckPrivateDirectory(directory); err == nil {
		return checkLocalCertificate(directory)
	} else if !errors.Is(err, os.ErrNotExist) {
		return err
	}
	if err := os.MkdirAll(filepath.Dir(directory), 0o700); err != nil {
		return err
	}
	stage, err := appconfig.MkdirPrivateTemp(filepath.Dir(directory), ".tls-")
	if err != nil {
		return err
	}
	defer os.RemoveAll(stage)
	key, err := ecdsa.GenerateKey(elliptic.P256(), rand.Reader)
	if err != nil {
		return err
	}
	serial, err := rand.Int(rand.Reader, new(big.Int).Lsh(big.NewInt(1), 128))
	if err != nil {
		return err
	}
	now := time.Now()
	template := &x509.Certificate{
		SerialNumber: serial, Subject: pkix.Name{CommonName: "OfficeRoutines localhost"},
		DNSNames: []string{"localhost"}, NotBefore: now.Add(-time.Minute), NotAfter: now.AddDate(1, 0, 0),
		KeyUsage: x509.KeyUsageDigitalSignature, ExtKeyUsage: []x509.ExtKeyUsage{x509.ExtKeyUsageServerAuth},
		BasicConstraintsValid: true,
	}
	certificate, err := x509.CreateCertificate(rand.Reader, template, template, &key.PublicKey, key)
	if err != nil {
		return err
	}
	private, err := x509.MarshalPKCS8PrivateKey(key)
	if err != nil {
		return err
	}
	if err := os.WriteFile(filepath.Join(stage, "localhost.crt"), pem.EncodeToMemory(&pem.Block{Type: "CERTIFICATE", Bytes: certificate}), 0o600); err != nil {
		return err
	}
	if err := os.WriteFile(filepath.Join(stage, "localhost.key"), pem.EncodeToMemory(&pem.Block{Type: "PRIVATE KEY", Bytes: private}), 0o600); err != nil {
		return err
	}
	if err := publish.MoveNew(stage, directory); errors.Is(err, os.ErrExist) {
		return checkLocalCertificate(directory)
	} else {
		return err
	}
}

func checkLocalCertificate(directory string) error {
	if err := appconfig.CheckPrivateDirectory(directory); err != nil {
		return err
	}
	private, _, err := appconfig.ReadPrivateFile(filepath.Join(directory, "localhost.key"), 32<<10)
	if err != nil {
		return err
	}
	certificate, err := os.ReadFile(filepath.Join(directory, "localhost.crt"))
	if err != nil {
		return err
	}
	pair, err := tls.X509KeyPair(certificate, private)
	if err != nil {
		return err
	}
	leaf := pair.Leaf
	if err := leaf.VerifyHostname("localhost"); err != nil {
		return err
	}
	// The Windows pilot installs the generated leaf in the user's trust
	// store. Only the dedicated localhost certificate is eligible there.
	if runtime.GOOS == "windows" {
		name := leaf.Subject.CommonName
		if leaf.IsCA || (name != "OfficeRoutines localhost" && name != "OfficeRelay localhost") ||
			len(leaf.DNSNames) != 1 || leaf.DNSNames[0] != "localhost" ||
			len(leaf.IPAddresses)+len(leaf.EmailAddresses)+len(leaf.URIs) != 0 ||
			len(leaf.ExtKeyUsage) != 1 || leaf.ExtKeyUsage[0] != x509.ExtKeyUsageServerAuth || len(leaf.UnknownExtKeyUsage) != 0 {
			return fmt.Errorf("the saved certificate is not an OfficeRoutines localhost server certificate")
		}
		if err := leaf.CheckSignature(leaf.SignatureAlgorithm, leaf.RawTBSCertificate, leaf.Signature); err != nil {
			return fmt.Errorf("the saved localhost certificate is not self-signed: %w", err)
		}
	}
	if time.Now().Before(pair.Leaf.NotBefore) || !time.Now().Before(pair.Leaf.NotAfter) {
		return fmt.Errorf("the saved localhost certificate is outside its validity period")
	}
	return nil
}

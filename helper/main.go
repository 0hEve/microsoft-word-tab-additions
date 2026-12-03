// word-tabs-helper serves the Tabs add-in to Microsoft Word from this Mac,
// so the add-in works without internet. Word only loads add-ins over https,
// so the helper also keeps a local certificate for "localhost" up to date.
// Once a day it checks GitHub for a newer release and installs it.
package main

import (
	"archive/zip"
	"bytes"
	"crypto/ecdsa"
	"crypto/elliptic"
	"crypto/rand"
	"crypto/sha256"
	"crypto/tls"
	"crypto/x509"
	"crypto/x509/pkix"
	"encoding/hex"
	"encoding/json"
	"encoding/pem"
	"errors"
	"flag"
	"fmt"
	"io"
	"log"
	"math/big"
	"net"
	"net/http"
	"os"
	"path/filepath"
	"strconv"
	"strings"
	"sync"
	"time"
)

const (
	repo      = "0hEve/microsoft-word-tab-additions"
	assetName = "word-tabs-mac.zip"
	port      = 47913
)

var (
	appDir    string
	version   = "dev" // set at build time with -ldflags "-X main.version=..."
	certMu    sync.Mutex
	certCache *tls.Certificate
	certUntil time.Time
)

func main() {
	home, _ := os.UserHomeDir()
	flag.StringVar(&appDir, "dir", filepath.Join(home, "Library", "Application Support", "WordTabAdditions"), "install folder")
	initCerts := flag.Bool("init-certs", false, "create the local certificate authority and exit")
	updateNow := flag.Bool("update-now", false, "check for an update once and exit")
	printVersion := flag.Bool("version", false, "print the version and exit")
	flag.Parse()

	if *printVersion {
		fmt.Println(version)
		return
	}
	if err := os.MkdirAll(filepath.Join(appDir, "certs"), 0o700); err != nil {
		log.Fatal(err)
	}
	if *initCerts {
		if _, _, err := loadOrCreateCA(); err != nil {
			log.Fatal(err)
		}
		fmt.Println(filepath.Join(appDir, "certs", "ca.pem"))
		return
	}
	if *updateNow {
		updated, err := checkForUpdate()
		if err != nil {
			log.Fatal(err)
		}
		fmt.Println("updated:", updated)
		return
	}

	go updateLoop()

	mux := http.NewServeMux()
	mux.HandleFunc("/api/info", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json")
		w.Header().Set("Cache-Control", "no-store")
		json.NewEncoder(w).Encode(map[string]string{"version": version})
	})
	mux.HandleFunc("/api/log", handleLog)
	mux.HandleFunc("/office/", serveOfficeJS)
	files := http.FileServer(http.Dir(filepath.Join(appDir, "www")))
	mux.HandleFunc("/", func(w http.ResponseWriter, r *http.Request) {
		// Always hand Word the current files, so updates show up right away.
		w.Header().Set("Cache-Control", "no-cache")
		files.ServeHTTP(w, r)
	})

	srv := &http.Server{
		Addr:              fmt.Sprintf("127.0.0.1:%d", port),
		Handler:           mux,
		ReadHeaderTimeout: 10 * time.Second,
		TLSConfig:         &tls.Config{GetCertificate: getCertificate, MinVersion: tls.VersionTLS12},
	}
	log.Printf("word-tabs-helper %s serving %s on https://localhost:%d", version, filepath.Join(appDir, "www"), port)
	log.Fatal(srv.ListenAndServeTLS("", ""))
}

// Microsoft's Office.js library is kept in a local copy, so the add-in also works
// offline. The copy is always served right away; when it is more than a day old it
// is refreshed from Microsoft's servers in the background, for the next load.
const officeCDN = "https://appsforoffice.microsoft.com/lib/1/hosted/"

var officeRefreshing sync.Map // rel path -> true while a background refresh runs

func serveOfficeJS(w http.ResponseWriter, r *http.Request) {
	rel := strings.TrimPrefix(r.URL.Path, "/office/")
	clean := filepath.Clean(rel)
	if rel == "" || strings.HasPrefix(clean, "..") || filepath.IsAbs(clean) || strings.ContainsAny(rel, "?#\\") {
		http.NotFound(w, r)
		return
	}
	local := filepath.Join(appDir, "office-cache", clean)
	fi, statErr := os.Stat(local)
	switch {
	case statErr != nil:
		// No copy yet: this load has to wait for Microsoft's servers once.
		if fetchOfficeFile(rel, local) == http.StatusNotFound {
			http.NotFound(w, r)
			return
		}
	case time.Since(fi.ModTime()) > 24*time.Hour:
		if _, busy := officeRefreshing.LoadOrStore(rel, true); !busy {
			go func() {
				defer officeRefreshing.Delete(rel)
				fetchOfficeFile(rel, local)
			}()
		}
	}
	if _, err := os.Stat(local); err != nil {
		http.Error(w, "Office.js is not available offline yet. Connect to the internet once.", http.StatusBadGateway)
		return
	}
	w.Header().Set("Cache-Control", "no-cache")
	http.ServeFile(w, r, local)
}

// fetchOfficeFile downloads one Office.js file into the local copy. It returns the
// HTTP status from Microsoft's servers, or 0 if they could not be reached.
func fetchOfficeFile(rel, local string) int {
	c := &http.Client{Timeout: 8 * time.Second}
	res, err := c.Get(officeCDN + rel)
	if err != nil {
		return 0
	}
	defer res.Body.Close()
	if res.StatusCode != http.StatusOK {
		return res.StatusCode
	}
	body, err := io.ReadAll(io.LimitReader(res.Body, 20<<20))
	if err != nil {
		return 0
	}
	if err := os.MkdirAll(filepath.Dir(local), 0o755); err != nil {
		return 0
	}
	tmp, err := os.CreateTemp(filepath.Dir(local), filepath.Base(local)+".*.tmp")
	if err != nil {
		return 0
	}
	_, werr := tmp.Write(body)
	cerr := tmp.Close()
	if werr != nil || cerr != nil || os.Rename(tmp.Name(), local) != nil {
		os.Remove(tmp.Name())
		return 0
	}
	return http.StatusOK
}

func handleLog(w http.ResponseWriter, r *http.Request) {
	if r.Method != http.MethodPost {
		http.Error(w, "POST only", http.StatusMethodNotAllowed)
		return
	}
	body, _ := io.ReadAll(io.LimitReader(r.Body, 256*1024))
	p := filepath.Join(appDir, "debug.log")
	if fi, err := os.Stat(p); err == nil && fi.Size() > 4<<20 {
		os.Remove(p)
	}
	f, err := os.OpenFile(p, os.O_CREATE|os.O_APPEND|os.O_WRONLY, 0o600)
	if err == nil {
		fmt.Fprintf(f, "%s %s\n", time.Now().Format("15:04:05"), bytes.TrimSpace(body))
		f.Close()
	}
	w.WriteHeader(http.StatusNoContent)
}

// ---- certificates ---------------------------------------------------------------

func writePEM(path, kind string, der []byte) error {
	return os.WriteFile(path, pem.EncodeToMemory(&pem.Block{Type: kind, Bytes: der}), 0o600)
}

func readPEM(path string) ([]byte, error) {
	b, err := os.ReadFile(path)
	if err != nil {
		return nil, err
	}
	blk, _ := pem.Decode(b)
	if blk == nil {
		return nil, errors.New("bad pem: " + path)
	}
	return blk.Bytes, nil
}

func serial() *big.Int {
	n, _ := rand.Int(rand.Reader, new(big.Int).Lsh(big.NewInt(1), 120))
	return n
}

// The certificate authority lives only on this Mac and is trusted once during install.
func loadOrCreateCA() (*x509.Certificate, *ecdsa.PrivateKey, error) {
	certPath := filepath.Join(appDir, "certs", "ca.pem")
	keyPath := filepath.Join(appDir, "certs", "ca-key.pem")
	if der, err := readPEM(certPath); err == nil {
		if kder, err := readPEM(keyPath); err == nil {
			c, err1 := x509.ParseCertificate(der)
			k, err2 := x509.ParseECPrivateKey(kder)
			if err1 == nil && err2 == nil {
				return c, k, nil
			}
		}
	}
	key, err := ecdsa.GenerateKey(elliptic.P256(), rand.Reader)
	if err != nil {
		return nil, nil, err
	}
	tpl := &x509.Certificate{
		SerialNumber:                serial(),
		Subject:                     pkix.Name{CommonName: "Word Tab Additions (this Mac only)"},
		NotBefore:                   time.Now().Add(-time.Hour),
		NotAfter:                    time.Now().AddDate(20, 0, 0),
		KeyUsage:                    x509.KeyUsageCertSign | x509.KeyUsageCRLSign,
		BasicConstraintsValid:       true,
		IsCA:                        true,
		MaxPathLenZero:              true,
		PermittedDNSDomainsCritical: true,
		PermittedDNSDomains:         []string{"localhost"},
		PermittedIPRanges:           []*net.IPNet{{IP: net.IPv4(127, 0, 0, 1), Mask: net.CIDRMask(32, 32)}},
	}
	der, err := x509.CreateCertificate(rand.Reader, tpl, tpl, &key.PublicKey, key)
	if err != nil {
		return nil, nil, err
	}
	kder, _ := x509.MarshalECPrivateKey(key)
	if err := writePEM(keyPath, "EC PRIVATE KEY", kder); err != nil {
		return nil, nil, err
	}
	if err := writePEM(certPath, "CERTIFICATE", der); err != nil {
		return nil, nil, err
	}
	c, _ := x509.ParseCertificate(der)
	return c, key, nil
}

// Server certificates are short-lived (macOS requires it) and renewed automatically.
func getCertificate(*tls.ClientHelloInfo) (*tls.Certificate, error) {
	certMu.Lock()
	defer certMu.Unlock()
	if certCache != nil && time.Now().Before(certUntil) {
		return certCache, nil
	}
	certPath := filepath.Join(appDir, "certs", "localhost.pem")
	keyPath := filepath.Join(appDir, "certs", "localhost-key.pem")
	if c, err := tls.LoadX509KeyPair(certPath, keyPath); err == nil {
		leaf, _ := x509.ParseCertificate(c.Certificate[0])
		if leaf != nil && time.Until(leaf.NotAfter) > 30*24*time.Hour {
			certCache, certUntil = &c, leaf.NotAfter.Add(-30*24*time.Hour)
			return certCache, nil
		}
	}
	ca, caKey, err := loadOrCreateCA()
	if err != nil {
		return nil, err
	}
	key, _ := ecdsa.GenerateKey(elliptic.P256(), rand.Reader)
	tpl := &x509.Certificate{
		SerialNumber: serial(),
		Subject:      pkix.Name{CommonName: "localhost"},
		DNSNames:     []string{"localhost"},
		IPAddresses:  []net.IP{net.IPv4(127, 0, 0, 1)},
		NotBefore:    time.Now().Add(-time.Hour),
		NotAfter:     time.Now().AddDate(0, 0, 390),
		KeyUsage:     x509.KeyUsageDigitalSignature,
		ExtKeyUsage:  []x509.ExtKeyUsage{x509.ExtKeyUsageServerAuth},
	}
	der, err := x509.CreateCertificate(rand.Reader, tpl, ca, &key.PublicKey, caKey)
	if err != nil {
		return nil, err
	}
	kder, _ := x509.MarshalECPrivateKey(key)
	writePEM(keyPath, "EC PRIVATE KEY", kder)
	writePEM(certPath, "CERTIFICATE", der)
	c, err := tls.LoadX509KeyPair(certPath, keyPath)
	if err != nil {
		return nil, err
	}
	certCache, certUntil = &c, tpl.NotAfter.Add(-30*24*time.Hour)
	return certCache, nil
}

// ---- updates --------------------------------------------------------------------

func updateLoop() {
	time.Sleep(2 * time.Minute)
	for {
		stamp := filepath.Join(appDir, "last-update-check")
		due := true
		if b, err := os.ReadFile(stamp); err == nil {
			if t, err := strconv.ParseInt(strings.TrimSpace(string(b)), 10, 64); err == nil {
				due = time.Since(time.Unix(t, 0)) > 24*time.Hour
			}
		}
		if due {
			os.WriteFile(stamp, []byte(strconv.FormatInt(time.Now().Unix(), 10)), 0o600)
			if updated, err := checkForUpdate(); err != nil {
				log.Printf("update check failed: %v", err)
			} else if updated {
				log.Printf("updated; restarting")
				os.Exit(0) // launchd starts the new version
			}
		}
		time.Sleep(time.Hour)
	}
}

func newer(a, b string) bool { // is a newer than b? (v1.2.3)
	pa := strings.Split(strings.TrimPrefix(a, "v"), ".")
	pb := strings.Split(strings.TrimPrefix(b, "v"), ".")
	for i := 0; i < 3; i++ {
		var x, y int
		if i < len(pa) {
			x, _ = strconv.Atoi(pa[i])
		}
		if i < len(pb) {
			y, _ = strconv.Atoi(pb[i])
		}
		if x != y {
			return x > y
		}
	}
	return false
}

func get(url string) ([]byte, error) {
	c := &http.Client{Timeout: 2 * time.Minute}
	req, _ := http.NewRequest("GET", url, nil)
	req.Header.Set("User-Agent", "word-tabs-helper")
	res, err := c.Do(req)
	if err != nil {
		return nil, err
	}
	defer res.Body.Close()
	if res.StatusCode != 200 {
		return nil, fmt.Errorf("%s: %s", url, res.Status)
	}
	return io.ReadAll(io.LimitReader(res.Body, 200<<20))
}

func checkForUpdate() (bool, error) {
	b, err := get("https://api.github.com/repos/" + repo + "/releases/latest")
	if err != nil {
		return false, err
	}
	var rel struct {
		Tag    string `json:"tag_name"`
		Assets []struct {
			Name string `json:"name"`
			URL  string `json:"browser_download_url"`
		} `json:"assets"`
	}
	if err := json.Unmarshal(b, &rel); err != nil {
		return false, err
	}
	if !newer(rel.Tag, version) {
		return false, nil
	}
	var zipURL, sumURL string
	for _, a := range rel.Assets {
		switch a.Name {
		case assetName:
			zipURL = a.URL
		case "SHA256SUMS":
			sumURL = a.URL
		}
	}
	if zipURL == "" || sumURL == "" {
		return false, errors.New("release is missing files")
	}
	data, err := get(zipURL)
	if err != nil {
		return false, err
	}
	sums, err := get(sumURL)
	if err != nil {
		return false, err
	}
	h := sha256.Sum256(data)
	if !strings.Contains(string(sums), hex.EncodeToString(h[:])+"  "+assetName) {
		return false, errors.New("download did not match its checksum")
	}
	return true, installZip(data)
}

// The release zip holds: www/…, bin/word-tabs-helper, VERSION.
func installZip(data []byte) error {
	zr, err := zip.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return err
	}
	stage := filepath.Join(appDir, "staging")
	os.RemoveAll(stage)
	for _, f := range zr.File {
		clean := filepath.Clean(f.Name)
		if strings.HasPrefix(clean, "..") || filepath.IsAbs(clean) {
			return errors.New("unsafe path in update: " + f.Name)
		}
		dst := filepath.Join(stage, clean)
		if f.FileInfo().IsDir() {
			os.MkdirAll(dst, 0o755)
			continue
		}
		os.MkdirAll(filepath.Dir(dst), 0o755)
		rc, err := f.Open()
		if err != nil {
			return err
		}
		mode := os.FileMode(0o644)
		if strings.HasPrefix(clean, "bin"+string(filepath.Separator)) {
			mode = 0o755
		}
		out, err := os.OpenFile(dst, os.O_CREATE|os.O_TRUNC|os.O_WRONLY, mode)
		if err != nil {
			rc.Close()
			return err
		}
		_, err = io.Copy(out, io.LimitReader(rc, 100<<20))
		rc.Close()
		out.Close()
		if err != nil {
			return err
		}
	}
	// Swap folders/files into place.
	for _, name := range []string{"www", filepath.Join("bin", "word-tabs-helper"), "VERSION"} {
		src := filepath.Join(stage, name)
		if _, err := os.Stat(src); err != nil {
			continue
		}
		dst := filepath.Join(appDir, name)
		os.MkdirAll(filepath.Dir(dst), 0o755)
		old := dst + ".old"
		os.RemoveAll(old)
		os.Rename(dst, old)
		if err := os.Rename(src, dst); err != nil {
			os.Rename(old, dst)
			return err
		}
		os.RemoveAll(old)
	}
	os.RemoveAll(stage)
	return nil
}

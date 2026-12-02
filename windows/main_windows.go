package main

import (
	"bytes"
	_ "embed"
	"errors"
	"fmt"
	"net/url"
	"os"
	"os/exec"
	"path/filepath"
	"regexp"
	"strings"
	"syscall"
	"time"
	"unsafe"
)

//go:embed payload.html
var payload []byte

const applicationName = "Паспорта вентиляции"

func main() {
	if err := launch(); err != nil {
		showStartupError(err.Error())
		os.Exit(1)
	}
}

func launch() error {
	browsers := browserPaths()
	if len(browsers) == 0 {
		return errors.New("Установите Microsoft Edge или Google Chrome, чтобы открыть программу.")
	}
	htmlPath, err := prepareApplication()
	if err != nil {
		return fmt.Errorf("Не удалось сохранить файлы приложения. Проверьте доступ к папке LocalAppData и повторите запуск.\n\n%w", err)
	}

	localURL := fileURL(htmlPath)
	for _, browser := range browsers {
		if err = startBrowser(browser, localURL); err == nil {
			return nil
		}
	}
	return fmt.Errorf("Не удалось открыть окно приложения в Microsoft Edge или Google Chrome.\n\n%w", err)
}

func startBrowser(browser, localURL string) error {
	command := exec.Command(browser, "--app="+localURL)
	if err := command.Start(); err != nil {
		return err
	}

	finished := make(chan error, 1)
	go func() { finished <- command.Wait() }()

	timer := time.NewTimer(300 * time.Millisecond)
	defer timer.Stop()
	select {
	case err := <-finished:
		return err
	case <-timer.C:
		return nil
	}
}

func prepareApplication() (string, error) {
	cache, err := os.UserCacheDir()
	if err != nil {
		return "", err
	}
	directory := filepath.Join(cache, "VentilationPassports")
	if err = os.MkdirAll(directory, 0700); err != nil {
		return "", err
	}
	destination := filepath.Join(directory, "app.html")
	if existing, readErr := os.ReadFile(destination); readErr == nil && bytes.Equal(existing, payload) {
		return destination, nil
	}

	staging, err := os.CreateTemp(directory, "app-*.html")
	if err != nil {
		return "", err
	}
	defer os.Remove(staging.Name())
	if _, err = staging.Write(payload); err != nil {
		_ = staging.Close()
		return "", err
	}
	if err = staging.Close(); err != nil {
		return "", err
	}
	if err := installPayload(staging.Name(), destination); err != nil {
		return "", err
	}
	return destination, nil
}

func installPayload(staging, destination string) error {
	const sharingViolation syscall.Errno = 32
	const retryInterval = 20 * time.Millisecond
	const retryWindow = 200 * time.Millisecond

	initialErr := os.Rename(staging, destination)
	deadline := time.Now().Add(retryWindow)
	for err := initialErr; err != nil; err = os.Rename(staging, destination) {
		if existing, readErr := os.ReadFile(destination); readErr == nil && bytes.Equal(existing, payload) {
			return nil
		}
		if !errors.Is(err, syscall.ERROR_ACCESS_DENIED) && !errors.Is(err, sharingViolation) {
			return initialErr
		}
		if time.Until(deadline) <= retryInterval {
			return initialErr
		}
		time.Sleep(retryInterval)
		if !time.Now().Before(deadline) {
			return initialErr
		}
	}
	return nil
}

func fileURL(path string) string {
	slashPath := filepath.ToSlash(filepath.Clean(path))
	if serverPath, isNetwork := strings.CutPrefix(slashPath, "//"); isNetwork {
		host, resource, _ := strings.Cut(serverPath, "/")
		return (&url.URL{Scheme: "file", Host: host, Path: "/" + resource}).String()
	}
	return (&url.URL{Scheme: "file", Path: "/" + slashPath}).String()
}

type browserLocation struct {
	executable string
	directory  string
}

func browserPaths() []string {
	programs := []browserLocation{
		{"msedge.exe", filepath.Join("Microsoft", "Edge", "Application")},
		{"chrome.exe", filepath.Join("Google", "Chrome", "Application")},
	}
	seen := make(map[string]bool)
	var supported []string
	add := func(candidate string) {
		if !filepath.IsAbs(candidate) {
			return
		}
		resolved := filepath.Clean(candidate)
		key := strings.ToLower(resolved)
		if seen[key] {
			return
		}
		seen[key] = true
		if info, err := os.Stat(resolved); err == nil && info.Mode().IsRegular() {
			supported = append(supported, resolved)
		}
	}
	for _, browser := range programs {
		key := "Software\\Microsoft\\Windows\\CurrentVersion\\App Paths\\" + browser.executable
		for _, root := range []syscall.Handle{syscall.HKEY_CURRENT_USER, syscall.HKEY_LOCAL_MACHINE} {
			for _, view := range []uint32{syscall.KEY_WOW64_64KEY, syscall.KEY_WOW64_32KEY} {
				add(registeredPath(root, view, key))
			}
		}
		for _, location := range []string{"ProgramFiles(x86)", "ProgramW6432", "ProgramFiles", "LOCALAPPDATA"} {
			if base := os.Getenv(location); base != "" {
				add(filepath.Join(base, browser.directory, browser.executable))
			}
		}
	}
	return supported
}

var environmentReference = regexp.MustCompile(`%([^%]+)%`)

func registeredPath(root syscall.Handle, view uint32, key string) string {
	subkey, err := syscall.UTF16PtrFromString(key)
	if err != nil {
		return ""
	}
	var handle syscall.Handle
	if err := syscall.RegOpenKeyEx(root, subkey, 0, syscall.KEY_QUERY_VALUE|view, &handle); err != nil {
		return ""
	}
	defer syscall.RegCloseKey(handle)

	var kind, bytes uint32
	if err := syscall.RegQueryValueEx(handle, nil, nil, &kind, nil, &bytes); err != nil {
		return ""
	}
	if bytes < 2 || bytes > 65536 || bytes%2 != 0 || (kind != syscall.REG_SZ && kind != syscall.REG_EXPAND_SZ) {
		return ""
	}

	value := make([]uint16, bytes/2)
	if err := syscall.RegQueryValueEx(handle, nil, nil, &kind, (*byte)(unsafe.Pointer(&value[0])), &bytes); err != nil {
		return ""
	}
	path := strings.Trim(strings.TrimSpace(syscall.UTF16ToString(value)), "\"")
	if kind == syscall.REG_EXPAND_SZ {
		path = environmentReference.ReplaceAllStringFunc(path, func(reference string) string {
			if value, found := os.LookupEnv(reference[1 : len(reference)-1]); found {
				return value
			}
			return reference
		})
	}
	return path
}

func showStartupError(message string) {
	messageBox := syscall.NewLazyDLL("user32.dll").NewProc("MessageBoxW")
	caption, _ := syscall.UTF16PtrFromString(applicationName)
	text, err := syscall.UTF16PtrFromString(message)
	if err != nil {
		text, _ = syscall.UTF16PtrFromString("Не удалось запустить программу.")
	}
	const iconError = 0x10
	const setForeground = 0x10000
	_, _, _ = messageBox.Call(0, uintptr(unsafe.Pointer(text)), uintptr(unsafe.Pointer(caption)), iconError|setForeground)
}

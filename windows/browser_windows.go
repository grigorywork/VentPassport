package main

import (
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

func startBrowser(browser, localURL string) error {
	command := exec.Command(browser, "--app="+localURL)
	if err := command.Start(); err != nil {
		return err
	}

	finished := make(chan error, 1)
	go func() { finished <- command.Wait() }()

	select {
	case err := <-finished:
		return err
	case <-time.After(300 * time.Millisecond):
		return nil
	}
}

func fileURL(path string) string {
	slashPath := filepath.ToSlash(filepath.Clean(path))
	// Extended drive and UNC paths use their regular form in a file URL.
	if extendedPath, ok := strings.CutPrefix(slashPath, "//?/"); ok {
		const uncPrefix = "UNC/"
		if len(extendedPath) >= len(uncPrefix) && strings.EqualFold(extendedPath[:len(uncPrefix)], uncPrefix) {
			slashPath = "//" + extendedPath[len(uncPrefix):]
		} else if len(extendedPath) >= 3 && extendedPath[1:3] == ":/" {
			drive := extendedPath[0]
			if ('A' <= drive && drive <= 'Z') || ('a' <= drive && drive <= 'z') {
				slashPath = extendedPath
			}
		}
	}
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

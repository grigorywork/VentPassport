package main

import (
	"bytes"
	_ "embed"
	"errors"
	"fmt"
	"os"
	"path/filepath"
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

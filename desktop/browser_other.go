//go:build !windows

package main

// 非 Windows（只供開發測試）：印出網址，不開瀏覽器
import (
	"fmt"
	"os"
)

func openWindow(u string) { fmt.Println("open", u) }

func fatal(msg string) {
	fmt.Fprintln(os.Stderr, msg)
	os.Exit(1)
}

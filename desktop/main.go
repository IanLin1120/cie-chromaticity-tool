// CIE 色度圖工具 - Windows 免安裝版
//
// 單一 exe：內含網頁與所有元件（Excel、文字辨識、字型），在本機 127.0.0.1 提供網頁，
// 再用 Microsoft Edge 的「應用程式視窗」開啟（找不到 Edge 時改用 Chrome 或預設瀏覽器）。
// 不需要安裝、不需要網路、不寫入登錄檔；視窗全部關閉後程式會自行結束。
package main

import (
	"embed"
	"fmt"
	"io/fs"
	"mime"
	"net"
	"net/http"
	"os"
	"strconv"
	"sync"
	"time"
)

//go:embed web
var webFS embed.FS

const (
	appTitle  = "CIE 色度圖工具"
	signature = "cie-chromaticity-tool-desktop"
	// 視窗全部關閉後等這麼久才結束（重新整理、或很快再開一次時可以沿用）
	idleExit = 90 * time.Second
	// 一直沒有視窗連上（瀏覽器開不起來）時，最多等這麼久
	noClientExit = 3 * time.Minute
)

// 固定的連接埠，讓瀏覽器保存的設定（localStorage）每次都能沿用
var ports = []int{38517, 38527, 38537, 38547}

var (
	mu       sync.Mutex
	clients  int
	lastSeen = time.Now()
	everConn bool
)

func main() {
	mime.AddExtensionType(".woff2", "font/woff2")
	mime.AddExtensionType(".js", "text/javascript; charset=utf-8")
	mime.AddExtensionType(".gz", "application/gzip")
	mime.AddExtensionType(".webmanifest", "application/manifest+json")

	// 已經在執行：直接再開一個視窗
	for _, p := range ports {
		if probe(p) {
			openWindow(pageURL(p))
			return
		}
	}

	var ln net.Listener
	for _, p := range ports {
		if l, err := net.Listen("tcp", "127.0.0.1:"+strconv.Itoa(p)); err == nil {
			ln = l
			break
		}
	}
	if ln == nil {
		l, err := net.Listen("tcp", "127.0.0.1:0")
		if err != nil {
			fatal("無法啟動本機服務：" + err.Error())
		}
		ln = l
	}
	port := ln.Addr().(*net.TCPAddr).Port

	sub, _ := fs.Sub(webFS, "web")
	files := http.FileServer(http.FS(sub))
	mux := http.NewServeMux()
	mux.HandleFunc("/__ping", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Cache-Control", "no-store")
		fmt.Fprint(w, signature)
	})
	mux.HandleFunc("/__alive", alive)
	mux.Handle("/", http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Cache-Control", "no-cache")
		w.Header().Set("X-Content-Type-Options", "nosniff")
		files.ServeHTTP(w, r)
	}))
	srv := &http.Server{Handler: mux, ReadHeaderTimeout: 10 * time.Second}
	go srv.Serve(ln)

	openWindow(pageURL(port))

	// 沒有任何視窗連著一段時間後結束
	for range time.Tick(5 * time.Second) {
		mu.Lock()
		n, idle, ever := clients, time.Since(lastSeen), everConn
		mu.Unlock()
		if n == 0 && ((ever && idle > idleExit) || (!ever && idle > noClientExit)) {
			os.Exit(0)
		}
	}
}

// 每個開著的頁面維持一條 Server-Sent Events 連線；連線數歸零代表視窗都關了
func alive(w http.ResponseWriter, r *http.Request) {
	fl, ok := w.(http.Flusher)
	if !ok {
		http.Error(w, "streaming unsupported", http.StatusInternalServerError)
		return
	}
	w.Header().Set("Content-Type", "text/event-stream")
	w.Header().Set("Cache-Control", "no-store")
	mu.Lock()
	clients++
	everConn = true
	mu.Unlock()
	defer func() {
		mu.Lock()
		clients--
		lastSeen = time.Now()
		mu.Unlock()
	}()
	fmt.Fprint(w, "retry: 2000\n\n")
	fl.Flush()
	t := time.NewTicker(20 * time.Second)
	defer t.Stop()
	for {
		select {
		case <-r.Context().Done():
			return
		case <-t.C:
			if _, err := fmt.Fprint(w, ": keep-alive\n\n"); err != nil {
				return
			}
			fl.Flush()
		}
	}
}

func pageURL(port int) string { return "http://127.0.0.1:" + strconv.Itoa(port) + "/index.html" }

func probe(port int) bool {
	c := http.Client{Timeout: 700 * time.Millisecond}
	resp, err := c.Get("http://127.0.0.1:" + strconv.Itoa(port) + "/__ping")
	if err != nil {
		return false
	}
	defer resp.Body.Close()
	b := make([]byte, len(signature))
	n, _ := resp.Body.Read(b)
	return string(b[:n]) == signature
}

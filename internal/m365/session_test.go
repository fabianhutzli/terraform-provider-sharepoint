package m365

import (
	"context"
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"testing"
	"time"
)

// homeLoggingCLI puts a stand-in m365 on PATH that logs each call as
// "<HOME> <args>", reports v12, and succeeds.
func homeLoggingCLI(t *testing.T) string {
	t.Helper()
	dir := t.TempDir()
	log := filepath.Join(dir, "calls.log")
	script := fmt.Sprintf(`#!/bin/sh
echo "$HOME|$XDG_CONFIG_HOME|$*" >> %q
case "$1" in version) echo '"v12.0.0"' ;; *) echo '{}' ;; esac
`, log)
	if err := os.WriteFile(filepath.Join(dir, "m365"), []byte(script), 0o700); err != nil {
		t.Fatal(err)
	}
	t.Setenv("PATH", dir+string(os.PathListSeparator)+os.Getenv("PATH"))
	return log
}

func readCalls(t *testing.T, log string) [][]string {
	t.Helper()
	data, err := os.ReadFile(log)
	if err != nil {
		t.Fatal(err)
	}
	var calls [][]string
	for _, line := range strings.Split(strings.TrimSpace(string(data)), "\n") {
		calls = append(calls, strings.SplitN(line, "|", 3))
	}
	return calls
}

func TestPrivateSession(t *testing.T) {
	log := homeLoggingCLI(t)
	t.Cleanup(RemoveSessionDirs)
	a := &Runner{AuthType: AuthTypeIdentity}
	b := &Runner{AuthType: AuthTypeIdentity}
	if _, err := a.Run(context.Background(), "spo", "web", "get"); err != nil {
		t.Fatal(err)
	}
	if _, err := b.Run(context.Background(), "spo", "web", "get"); err != nil {
		t.Fatal(err)
	}

	homes := map[string]bool{}
	for _, call := range readCalls(t, log) {
		home, xdg, args := call[0], call[1], call[2]
		if strings.HasPrefix(args, "logout") {
			t.Errorf("a private session logged out: %q", args)
		}
		if !strings.Contains(filepath.Base(home), sessionDirPrefix) {
			t.Errorf("HOME = %q, want a session directory", home)
		}
		if xdg != filepath.Join(home, ".config") {
			t.Errorf("XDG_CONFIG_HOME = %q, want it under HOME %q", xdg, home)
		}
		homes[home] = true
	}
	if len(homes) != 2 {
		t.Fatalf("got %d session directories, want one per Runner: %v", len(homes), homes)
	}
	for home := range homes {
		info, err := os.Stat(home)
		if err != nil {
			t.Fatal(err)
		}
		if info.Mode().Perm() != 0o700 {
			t.Errorf("%s has mode %v, want 0700", home, info.Mode().Perm())
		}
	}

	RemoveSessionDirs()
	for home := range homes {
		if _, err := os.Stat(home); !os.IsNotExist(err) {
			t.Errorf("%s still exists after RemoveSessionDirs", home)
		}
	}
}

func TestSharedSession(t *testing.T) {
	log := homeLoggingCLI(t)
	t.Setenv("HOME", "/home/someone")
	r := &Runner{AuthType: AuthTypeIdentity, SharedSession: true}
	if _, err := r.Run(context.Background(), "spo", "web", "get"); err != nil {
		t.Fatal(err)
	}
	loggedOut := false
	for _, call := range readCalls(t, log) {
		if call[0] != "/home/someone" {
			t.Errorf("HOME = %q, want the user's", call[0])
		}
		if strings.HasPrefix(call[2], "logout") {
			loggedOut = true
		}
	}
	if !loggedOut {
		t.Error("a shared session didn't log out before logging in")
	}
}

func TestSessionEnv(t *testing.T) {
	env := sessionEnv([]string{"PATH=/bin", "HOME=/home/me", "UserProfile=C:\\Users\\me", "XDG_CONFIG_HOME=/x", "HTTPS_PROXY=p"}, "/tmp/s")
	want := []string{"PATH=/bin", "HTTPS_PROXY=p", "HOME=/tmp/s", "USERPROFILE=/tmp/s", "XDG_CONFIG_HOME=" + filepath.Join("/tmp/s", ".config")}
	if strings.Join(env, ";") != strings.Join(want, ";") {
		t.Errorf("sessionEnv = %v\nwant         %v", env, want)
	}
}

func TestSweepStaleSessionDirs(t *testing.T) {
	t.Setenv("TMPDIR", t.TempDir())
	old, err := os.MkdirTemp("", sessionDirPrefix)
	if err != nil {
		t.Fatal(err)
	}
	fresh, err := os.MkdirTemp("", sessionDirPrefix)
	if err != nil {
		t.Fatal(err)
	}
	other, err := os.MkdirTemp("", "something-else-")
	if err != nil {
		t.Fatal(err)
	}
	past := time.Now().Add(-48 * time.Hour)
	if err := os.Chtimes(old, past, past); err != nil {
		t.Fatal(err)
	}
	if err := os.Chtimes(other, past, past); err != nil {
		t.Fatal(err)
	}

	SweepStaleSessionDirs(24 * time.Hour)
	if _, err := os.Stat(old); !os.IsNotExist(err) {
		t.Error("stale session directory wasn't removed")
	}
	for _, dir := range []string{fresh, other} {
		if _, err := os.Stat(dir); err != nil {
			t.Errorf("%s was removed: %v", dir, err)
		}
	}
}

func TestSessionLinksLibraryOnMacOS(t *testing.T) {
	if runtime.GOOS != "darwin" {
		t.Skip("only macOS needs the keychain link")
	}
	home := t.TempDir()
	keep := filepath.Join(home, "Library", "Keychains", "login.keychain-db")
	if err := os.MkdirAll(filepath.Dir(keep), 0o700); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(keep, []byte("x"), 0o600); err != nil {
		t.Fatal(err)
	}
	t.Setenv("HOME", home)

	dir, err := newSessionDir()
	if err != nil {
		t.Fatal(err)
	}
	target, err := os.Readlink(filepath.Join(dir, "Library"))
	if err != nil || target != filepath.Join(home, "Library") {
		t.Errorf("Library link = %q, %v, want %q", target, err, filepath.Join(home, "Library"))
	}

	RemoveSessionDirs()
	if _, err := os.Stat(dir); !os.IsNotExist(err) {
		t.Error("session directory still exists")
	}
	if _, err := os.Stat(keep); err != nil {
		t.Errorf("removing the session deleted the user's Library: %v", err)
	}
}

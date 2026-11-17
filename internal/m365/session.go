package m365

import (
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"strings"
	"sync"
	"time"
)

// The m365 CLI keeps its connection, including the certificate, its password
// and access tokens, in files in the user's home directory, and its settings
// under the XDG config directory. Shared between processes, that lets two
// provider instances, or a provider and someone's interactive CLI session,
// overwrite each other's sign-in. Each Runner therefore gives its CLI
// processes a private home directory of their own, which is removed when the
// provider exits.
//
// MSAL's token cache is the exception: version 12 of the CLI keeps it in the
// operating system's credential store (the Keychain, DPAPI or libsecret),
// under one fixed name whatever the home directory. Tokens there are keyed by
// app and tenant, and an app-only token lost to a concurrent write is simply
// requested again with the certificate. On macOS, the Security framework finds
// the login keychain through $HOME/Library, so a session directory links its
// Library to the user's own. What mustn't happen is `m365 logout`,
// which empties that store for every process on the machine; with a fresh
// home directory there is no session to log out of, so a Runner with its own
// session never runs it.

// sessionDirPrefix starts the name of every session directory, so stale
// ones can be found again.
const sessionDirPrefix = "terraform-provider-sharepoint-m365-"

// SharedSessionEnv, set to "true", makes Runners use the CLI's session in the
// user's real home directory, as versions before 0.3.0 did.
const SharedSessionEnv = "SHAREPOINT_M365_SHARED_SESSION"

var (
	sessionDirsMu sync.Mutex
	sessionDirs   []string
)

// newSessionDir creates a private directory to serve as a CLI home directory
// and records it for RemoveSessionDirs.
func newSessionDir() (string, error) {
	dir, err := os.MkdirTemp("", sessionDirPrefix)
	if err != nil {
		return "", err
	}
	// MkdirTemp already creates it as 0700; make sure of it whatever the umask.
	if err := os.Chmod(dir, 0o700); err != nil {
		_ = os.RemoveAll(dir)
		return "", err
	}
	if runtime.GOOS == "darwin" {
		if err := linkLibrary(dir); err != nil {
			_ = os.RemoveAll(dir)
			return "", err
		}
	}
	sessionDirsMu.Lock()
	sessionDirs = append(sessionDirs, dir)
	sessionDirsMu.Unlock()
	return dir, nil
}

// linkLibrary links dir/Library to the user's ~/Library, where macOS keeps
// the keychain the CLI stores its tokens in. Without it, the CLI fails with
// "CachePersistenceError: Verifing persistence failed". os.RemoveAll removes
// the link, never what it points to.
func linkLibrary(dir string) error {
	home, err := os.UserHomeDir()
	if err != nil {
		return fmt.Errorf("finding the home directory: %w", err)
	}
	return os.Symlink(filepath.Join(home, "Library"), filepath.Join(dir, "Library"))
}

// RemoveSessionDirs removes the session directories this process created.
// The provider calls it when Terraform stops it.
func RemoveSessionDirs() {
	sessionDirsMu.Lock()
	defer sessionDirsMu.Unlock()
	for _, dir := range sessionDirs {
		_ = os.RemoveAll(dir)
	}
	sessionDirs = nil
}

// SweepStaleSessionDirs removes session directories older than maxAge, left
// behind by provider processes that were killed before they could clean up.
// Errors are ignored: another user's directories, for one, can't be removed.
func SweepStaleSessionDirs(maxAge time.Duration) {
	entries, err := os.ReadDir(os.TempDir())
	if err != nil {
		return
	}
	cutoff := time.Now().Add(-maxAge)
	for _, entry := range entries {
		if !entry.IsDir() || !strings.HasPrefix(entry.Name(), sessionDirPrefix) {
			continue
		}
		info, err := entry.Info()
		if err != nil || info.ModTime().After(cutoff) {
			continue
		}
		_ = os.RemoveAll(filepath.Join(os.TempDir(), entry.Name()))
	}
}

// sessionEnv returns environ with the home and config directories pointed at
// dir. HOME is what Node.js uses on Unix, USERPROFILE on Windows, and
// XDG_CONFIG_HOME is where the CLI keeps its settings when it is set.
func sessionEnv(environ []string, dir string) []string {
	env := make([]string, 0, len(environ)+3)
	for _, kv := range environ {
		name, _, _ := strings.Cut(kv, "=")
		switch strings.ToUpper(name) {
		case "HOME", "USERPROFILE", "XDG_CONFIG_HOME":
			continue
		}
		env = append(env, kv)
	}
	return append(env,
		"HOME="+dir,
		"USERPROFILE="+dir,
		"XDG_CONFIG_HOME="+filepath.Join(dir, ".config"),
	)
}

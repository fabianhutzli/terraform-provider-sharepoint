// Package m365 wraps the m365 CLI (the Node.js command-line tool from
// @pnp/cli-microsoft365), handling app-only login and running commands
// against a Microsoft 365 tenant.
package m365

import (
	"bytes"
	"context"
	"encoding/base64"
	"errors"
	"fmt"
	"os"
	"os/exec"
	"regexp"
	"slices"
	"strconv"
	"strings"
	"sync"
	"time"
)

// Authentication types supported by Runner, named after the m365 CLI's
// `login --authType` values they map to.
const (
	AuthTypeCertificate       = "certificate"
	AuthTypeIdentity          = "identity"
	AuthTypeFederatedIdentity = "federatedIdentity"
)

// Runner executes m365 CLI commands against a Microsoft 365 tenant using
// app-only authentication: an Entra ID app with a certificate, an Azure
// managed identity, or workload identity federation from a CI/CD pipeline.
//
// Login is performed once per Runner lifetime via sync.Once, after checking
// that the CLI is at least MinCLIMajorVersion; subsequent Run and Exec calls
// reuse that session. Unless SharedSession is set, the session lives in a
// private home directory of this Runner's own (see session.go), so it can't
// be disturbed by, or disturb, other CLI sessions on the machine.
// Secrets never appear on the login command line: a base64 certificate and
// the certificate password are each written to a private temp file that is
// removed right after login, and passed to the CLI by path (`@<path>` for the
// password, which the CLI replaces with the file's contents). Any occurrence
// of the password in CLI error output is also scrubbed (see exec below).
//
// One Runner is shared by every resource in the provider for the lifetime of
// a single `terraform apply`, and Terraform invokes multiple resources'
// CRUD methods concurrently (parallelism defaults to 10). The m365 CLI is
// not safe for that: each invocation is a fresh process that reads/writes
// its session file on disk, and two of those racing
// can transiently clobber each other, surfacing as a spurious "Log in to
// Microsoft 365 first" error from a command that runs moments after a
// successful login. execMu serializes every actual `m365` subprocess this
// Runner launches (see exec) so at most one is ever running at a time,
// trading a bit of apply-time parallelism for correctness.
type Runner struct {
	// AuthType is one of the AuthType* constants.
	AuthType string
	// ClientID is the Entra ID app's client ID for certificate and
	// federated identity auth. For identity auth it is the client ID of a
	// user-assigned managed identity, or empty to use the system-assigned one.
	ClientID   string
	TenantID   string
	CertPath   string
	CertBase64 string
	CertPass   string
	// SharedSession uses the CLI session in the user's real home directory
	// instead of a private one, and logs out of it before logging in.
	SharedSession bool

	sessionOnce sync.Once
	sessionDir  string
	sessionErr  error

	loginOnce sync.Once
	loginErr  error

	execMu sync.Mutex
}

func (r *Runner) Login(ctx context.Context) error {
	r.loginOnce.Do(func() { r.loginErr = r.doLogin(ctx) })
	return r.loginErr
}

func (r *Runner) doLogin(ctx context.Context) error {
	if err := r.checkVersion(ctx); err != nil {
		return err
	}

	// A shared session may hold someone else's sign-in, or one from before
	// permissions changed, so it is cleared first. Errors are ignored: there
	// may be no session to clear. A private session starts out empty, and
	// logout would also empty the machine-wide token cache (see session.go).
	if r.SharedSession {
		_, _ = r.exec(ctx, []string{"logout"})
	}

	args, cleanup, err := r.loginArgs()
	defer cleanup()
	if err != nil {
		return err
	}

	_, err = r.exec(ctx, args)
	return err
}

// MinCLIMajorVersion is the oldest m365 CLI major version the provider works
// with. Version 12 changed options and output the provider relies on, such as
// `spo site remove --permanent` and the navigation node commands.
const MinCLIMajorVersion = 12

// checkVersion fails if the installed m365 CLI is older than
// MinCLIMajorVersion, so an outdated CLI gives one clear error instead of
// failing commands.
func (r *Runner) checkVersion(ctx context.Context) error {
	out, err := r.exec(ctx, []string{"version", "--output", "json"})
	if err != nil {
		return fmt.Errorf("failed to get the m365 CLI version: %w", err)
	}
	major, err := parseCLIMajorVersion(out)
	if err != nil {
		return err
	}
	if major < MinCLIMajorVersion {
		return fmt.Errorf("the installed m365 CLI is %s, but this provider needs version %d or later. Update it with: npm install -g @pnp/cli-microsoft365@%d",
			strings.Trim(strings.TrimSpace(string(out)), `"`), MinCLIMajorVersion, MinCLIMajorVersion)
	}
	return nil
}

// parseCLIMajorVersion reads the major version from `m365 version --output
// json`, which prints a JSON string such as "v12.0.0".
func parseCLIMajorVersion(out []byte) (int, error) {
	v := strings.TrimPrefix(strings.Trim(strings.TrimSpace(string(out)), `"`), "v")
	major, _, _ := strings.Cut(v, ".")
	n, err := strconv.Atoi(major)
	if err != nil {
		return 0, fmt.Errorf("unexpected m365 CLI version output %q", strings.TrimSpace(string(out)))
	}
	return n, nil
}

// loginArgs builds the `m365 login` arguments for r.AuthType. Secrets are
// written to temp files; the returned cleanup
// removes them and must be called even when err is non-nil.
func (r *Runner) loginArgs() (args []string, cleanup func(), err error) {
	var tempFiles []string
	cleanup = func() {
		for _, f := range tempFiles {
			_ = os.Remove(f)
		}
	}
	writeTemp := func(pattern string, data []byte) (string, error) {
		path, err := writeTempFile(pattern, data)
		if path != "" {
			tempFiles = append(tempFiles, path)
		}
		return path, err
	}

	switch r.AuthType {
	case AuthTypeCertificate:
		certPath := r.CertPath
		if r.CertBase64 != "" {
			data, err := base64.StdEncoding.DecodeString(r.CertBase64)
			if err != nil {
				return nil, cleanup, fmt.Errorf("decoding certificate base64: %w", err)
			}
			if certPath, err = writeTemp("tf-m365-*.pfx", data); err != nil {
				return nil, cleanup, fmt.Errorf("writing temp cert file: %w", err)
			}
		}
		args = []string{
			"login",
			"--authType", AuthTypeCertificate,
			"--certificateFile", certPath,
			"--appId", r.ClientID,
			"--tenant", r.TenantID,
		}
		if r.CertPass != "" {
			passPath, err := writeTemp("tf-m365-pass-*", []byte(r.CertPass))
			if err != nil {
				return nil, cleanup, fmt.Errorf("writing temp password file: %w", err)
			}
			args = append(args, "--password", "@"+passPath)
		}

	case AuthTypeIdentity:
		args = []string{"login", "--authType", AuthTypeIdentity}
		if r.ClientID != "" {
			// The CLI takes a user-assigned managed identity's client ID
			// through --userName.
			args = append(args, "--userName", r.ClientID)
		}

	case AuthTypeFederatedIdentity:
		// The CLI gets the federation token from the CI environment itself
		// (GitHub Actions or Azure DevOps variables). In an Azure DevOps task
		// with a service connection, the CLI takes the app and tenant from
		// the service connection, so they are optional here.
		args = []string{"login", "--authType", AuthTypeFederatedIdentity}
		if r.ClientID != "" {
			args = append(args, "--appId", r.ClientID)
		}
		if r.TenantID != "" {
			args = append(args, "--tenant", r.TenantID)
		}

	default:
		return nil, cleanup, fmt.Errorf("unsupported auth type %q", r.AuthType)
	}

	return args, cleanup, nil
}

// writeTempFile writes data to a new temp file, readable only by the current
// user, and returns its path. On a write failure the path is still returned
// so the caller can remove the file.
func writeTempFile(pattern string, data []byte) (string, error) {
	tf, err := os.CreateTemp("", pattern)
	if err != nil {
		return "", err
	}
	if _, err := tf.Write(data); err != nil {
		_ = tf.Close()
		return tf.Name(), err
	}
	return tf.Name(), tf.Close()
}

// Run logs in (once) then executes an m365 command with --output json,
// returning the raw JSON bytes from stdout.
func (r *Runner) Run(ctx context.Context, args ...string) ([]byte, error) {
	if err := r.Login(ctx); err != nil {
		return nil, err
	}
	jsonArgs := append(slices.Clip(args), "--output", "json")
	out, err := r.exec(ctx, jsonArgs)
	if err != nil {
		return nil, r.withRequestDetails(ctx, jsonArgs, err)
	}
	return out, nil
}

// withRequestDetails adds the failed request's HTTP status and SharePoint
// error code to err, for IsNotFound. The CLI's error message can't be relied
// on for this: SharePoint translates it into the site's language, and several
// missing objects don't report "not found" at all. The status and code are
// only printed with --debug, so a failed command is run again with it.
//
// That is only safe for read-only commands, so anything but get and list
// keeps its plain error. --debug output includes the access token, so only the
// status and code are kept from it.
func (r *Runner) withRequestDetails(ctx context.Context, args []string, err error) error {
	verb := commandVerb(args)
	if (verb != "get" && verb != "list") || ctx.Err() != nil {
		return err
	}
	_, stderr, debugErr := r.run(ctx, append(slices.Clip(args), "--debug"))
	if debugErr == nil {
		return err
	}
	status, code := parseRequestError(stderr)
	if status == 0 {
		return err
	}
	return &commandError{message: err.Error(), verb: verb, status: status, code: code}
}

// commandName returns the command words of an m365 command, e.g. "spo site
// add", without its options.
func commandName(args []string) string {
	var words []string
	for _, arg := range args {
		if strings.HasPrefix(arg, "-") {
			break
		}
		words = append(words, arg)
	}
	return strings.Join(words, " ")
}

// commandVerb returns the last word of an m365 command, e.g. "get" for
// "spo list view get --webUrl ...".
func commandVerb(args []string) string {
	verb := ""
	for _, arg := range args {
		if strings.HasPrefix(arg, "-") {
			break
		}
		verb = arg
	}
	return verb
}

var (
	requestStatusPattern = regexp.MustCompile(`"status": (\d+)`)
	requestCodePattern   = regexp.MustCompile(`"code": "([^"]*)"`)
)

// parseRequestError extracts the HTTP status and SharePoint error code of the
// last failed request from the CLI's --debug output. status is 0 if no request
// failed, as when the CLI itself raises the error after a successful response.
func parseRequestError(debugOutput []byte) (status int, code string) {
	i := bytes.LastIndex(debugOutput, []byte("Request error:"))
	if i < 0 {
		return 0, ""
	}
	failed := debugOutput[i:]
	if m := requestStatusPattern.FindSubmatch(failed); m != nil {
		status, _ = strconv.Atoi(string(m[1]))
	}
	if m := requestCodePattern.FindSubmatch(failed); m != nil {
		code = string(m[1])
	}
	return status, code
}

// commandError is a failed read-only command whose HTTP status and SharePoint
// error code are known. Its message is the CLI's, without any --debug output.
type commandError struct {
	message string
	verb    string
	status  int
	code    string
}

func (e *commandError) Error() string { return e.message }

// argumentExceptionCode is SharePoint's code for System.ArgumentException.
const argumentExceptionCode = "-2147024809,"

// isMissing reports whether the request failed because the object doesn't
// exist. Fields, views and role definitions answer a get for an unknown ID
// with a 400 ArgumentException rather than a 404. A get has no other arguments
// to reject than the ID and the site, so here it means the ID is unknown.
func (e *commandError) isMissing() bool {
	return e.status == 404 ||
		(e.status == 400 && e.verb == "get" && strings.HasPrefix(e.code, argumentExceptionCode))
}

// Request sends a raw REST request to SharePoint or Graph with `m365 request`,
// for operations no CLI command covers. body, if not nil, is sent as JSON.
// Each header becomes a `--<name> <value>` option, which the CLI turns into a
// request header. SharePoint responses are requested without OData metadata
// unless headers sets "accept", and a body is sent as JSON unless headers sets
// "content-type". A failed request is never repeated, because it
// may be a write.
func (r *Runner) Request(ctx context.Context, method, url string, body []byte, headers map[string]string) ([]byte, error) {
	args := []string{"request", "--url", url, "--method", method}
	if _, ok := headers["accept"]; !ok {
		args = append(args, "--accept", "application/json;odata=nometadata")
	}
	if body != nil {
		args = append(args, "--body", string(body))
		if _, ok := headers["content-type"]; !ok {
			args = append(args, "--content-type", "application/json;odata=nometadata")
		}
	}
	names := make([]string, 0, len(headers))
	for name := range headers {
		names = append(names, name)
	}
	slices.Sort(names)
	for _, name := range names {
		args = append(args, "--"+name, headers[name])
	}
	if err := r.Login(ctx); err != nil {
		return nil, err
	}
	return r.exec(ctx, args)
}

// Exec logs in (once) then executes an m365 command that produces no meaningful
// JSON output (register, remove, connect, disconnect, etc.).
func (r *Runner) Exec(ctx context.Context, args ...string) error {
	if err := r.Login(ctx); err != nil {
		return err
	}
	_, err := r.exec(ctx, args)
	return err
}

func (r *Runner) exec(ctx context.Context, args []string) ([]byte, error) {
	stdout, stderr, err := r.run(ctx, args)
	if err != nil && ctx.Err() != nil {
		// The context ended, usually because a resource's timeout ran out,
		// and the CLI was killed mid-command.
		return nil, fmt.Errorf("m365 %s was stopped before it finished: %w", commandName(args), ctx.Err())
	}
	if err != nil {
		msg := strings.TrimSpace(string(stderr))
		if msg == "" {
			msg = strings.TrimSpace(string(stdout))
		}
		if msg == "" {
			msg = err.Error()
		}
		msg = redactSecret(msg, r.CertPass)
		return nil, fmt.Errorf("%s", msg)
	}
	return bytes.TrimSpace(stdout), nil
}

// run launches one m365 process and returns its raw output.
//
// CLI v12 checks the operating system's credential store when it starts by
// writing and reading back a test entry, and two m365 processes doing that at
// the same moment, from different provider processes, make one of them fail
// with "CachePersistenceError: Verifing persistence failed". That happens
// before the CLI sends any request, so the command is safe to run again,
// even a write.
func (r *Runner) run(ctx context.Context, args []string) (stdout, stderr []byte, err error) {
	// Only one m365 CLI process at a time — see the Runner doc comment.
	r.execMu.Lock()
	defer r.execMu.Unlock()

	const attempts = 6
	for attempt := 1; ; attempt++ {
		stdout, stderr, err = r.runOnce(ctx, args)
		if err == nil || attempt == attempts || !isCachePersistenceCollision(stdout, stderr) {
			return stdout, stderr, err
		}
		select {
		case <-ctx.Done():
			return stdout, stderr, err
		case <-time.After(time.Duration(attempt) * 300 * time.Millisecond):
		}
	}
}

// isCachePersistenceCollision reports whether a failed CLI run failed in its
// credential store check (see run). The misspelling is the CLI's.
func isCachePersistenceCollision(stdout, stderr []byte) bool {
	for _, out := range [][]byte{stderr, stdout} {
		if bytes.Contains(out, []byte("CachePersistenceError")) && bytes.Contains(out, []byte("persistence failed")) {
			return true
		}
	}
	return false
}

func (r *Runner) runOnce(ctx context.Context, args []string) (stdout, stderr []byte, err error) {
	cmd := exec.CommandContext(ctx, "m365", args...)
	if !r.SharedSession {
		r.sessionOnce.Do(func() { r.sessionDir, r.sessionErr = newSessionDir() })
		if r.sessionErr != nil {
			return nil, nil, fmt.Errorf("creating a private m365 CLI session directory: %w", r.sessionErr)
		}
		cmd.Env = sessionEnv(os.Environ(), r.sessionDir)
	}
	var outBuf, errBuf bytes.Buffer
	cmd.Stdout = &outBuf
	cmd.Stderr = &errBuf
	err = cmd.Run()
	return outBuf.Bytes(), errBuf.Bytes(), err
}

// redactSecret replaces any occurrence of secret in msg with a placeholder.
// Used to keep sensitive values (e.g. the certificate password) out of
// error messages surfaced from the m365 CLI's own stdout/stderr, in case the
// CLI ever echoes back the arguments it was invoked with.
func redactSecret(msg, secret string) string {
	if secret == "" {
		return msg
	}
	return strings.ReplaceAll(msg, secret, "[REDACTED]")
}

// IsNotFound reports whether err is a "resource not found" response from the m365 CLI.
func IsNotFound(err error) bool {
	if err == nil {
		return false
	}
	var cmdErr *commandError
	if errors.As(err, &cmdErr) && cmdErr.isMissing() {
		return true
	}
	// Commands that can't be run again (see withRequestDetails), and errors
	// the CLI raises itself, which are always in English.
	msg := strings.ToLower(err.Error())
	return strings.Contains(msg, "not found") ||
		strings.Contains(msg, "couldn't find") ||
		strings.Contains(msg, "could not find") ||
		strings.Contains(msg, "does not exist") ||
		strings.Contains(msg, "no navigation node found") ||
		strings.Contains(msg, "404")
}

// NormalizeGUID strips the /Guid(...)/ wrapper that the SharePoint REST API
// occasionally includes in GUID fields before m365 CLI normalizes them.
func NormalizeGUID(s string) string {
	s = strings.TrimSpace(s)
	if strings.HasPrefix(s, "/Guid(") && strings.HasSuffix(s, ")/") {
		return s[6 : len(s)-2]
	}
	return s
}

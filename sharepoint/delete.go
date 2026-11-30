package sharepoint

import (
	"context"

	"github.com/fabianhutzli/terraform-provider-sharepoint/internal/m365"
)

// alreadyRemoved reports whether a failed remove can be ignored because the
// object is already gone, along with the list or site it belonged to.
//
// A remove's own error often doesn't say so in a way IsNotFound recognizes:
// SharePoint translates the message into the site's language ("Liste nicht
// vorhanden."), some commands only print "[object Object]", and removes aren't
// run again with --debug to get the HTTP status. That happens on every
// destroy of a configuration without references between its resources, such
// as one written by importgen, where Terraform deletes a site and its lists,
// views and groups at the same time. So getArgs, the read-only get for the
// same object, is run instead: it reports a missing object, list or site with
// a 404.
func alreadyRemoved(ctx context.Context, runner *m365.Runner, removeErr error, getArgs ...string) bool {
	if m365.IsNotFound(removeErr) {
		return true
	}
	if ctx.Err() != nil {
		return false
	}
	_, err := runner.Run(ctx, getArgs...)
	return m365.IsNotFound(err)
}

// siteGetArgs is the get alreadyRemoved runs for objects that have none of
// their own, such as site admins and safe domains: they're gone with the site.
func siteGetArgs(siteURL string) []string {
	return []string{"spo", "web", "get", "--url", siteURL}
}

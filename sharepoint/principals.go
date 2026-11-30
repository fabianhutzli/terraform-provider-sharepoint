package sharepoint

import (
	"regexp"
	"strings"
)

// entraGroupLogin matches the SharePoint login of an Entra group: a security
// group (c:0t.c|tenant|<id>) or a Microsoft 365 group's members
// (c:0o.c|federateddirectoryclaimprovider|<id>). A group-connected site's
// owners claim ends in "_o" and doesn't match.
var entraGroupLogin = regexp.MustCompile(`(?i)^c:0(?:t\.c\|tenant|o\.c\|federateddirectoryclaimprovider)\|([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})$`)

// entraGroupIDFromLogin returns the Entra group ID in a SharePoint login, in
// lower case.
func entraGroupIDFromLogin(login string) (string, bool) {
	m := entraGroupLogin.FindStringSubmatch(login)
	if m == nil {
		return "", false
	}
	return strings.ToLower(m[1]), true
}

// userLoginPrefix starts the SharePoint login of an Entra user.
const userLoginPrefix = "i:0#.f|membership|"

// upnFromLogin returns the user principal name in a SharePoint user login.
func upnFromLogin(login string) (string, bool) {
	if len(login) <= len(userLoginPrefix) || !strings.EqualFold(login[:len(userLoginPrefix)], userLoginPrefix) {
		return "", false
	}
	return login[len(userLoginPrefix):], true
}

// principalMatches reports whether a SharePoint login is the user with the
// given UPN or the Entra group with the given ID, ignoring case.
func principalMatches(login, upn, entraGroupID string) bool {
	if upn != "" {
		u, ok := upnFromLogin(login)
		return ok && strings.EqualFold(u, upn)
	}
	id, ok := entraGroupIDFromLogin(login)
	return ok && strings.EqualFold(id, entraGroupID)
}

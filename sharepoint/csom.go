package sharepoint

import (
	"bytes"
	"context"
	"encoding/json"
	"encoding/xml"
	"fmt"
	"net/url"
	"strings"

	"github.com/fabianhutzli/terraform-provider-sharepoint/internal/m365"
)

// CSOM (client.svc/ProcessQuery) is used for the few settings neither the
// m365 CLI nor SharePoint's REST API can change, such as a web's regional
// settings. A request is a list of actions on object paths; see
// https://learn.microsoft.com/openspecs/sharepoint_protocols/ms-csom.

// csomCurrentContext is the ObjectPaths entry for ClientContext.Current, with
// ID 0. The web is path 2 and the site collection path 1, see csomWebPaths.
const csomCurrentContext = `<StaticProperty Id="0" TypeId="{3747adcd-a3c3-41b9-bfab-4a64dd2f1e0a}" Name="Current" />`

// csomWebPaths are the object paths of the current site collection (1) and
// web (2).
const csomWebPaths = csomCurrentContext +
	`<Property Id="1" ParentId="0" Name="Site" />` +
	`<Property Id="2" ParentId="0" Name="Web" />`

// csomProcessQuery sends a CSOM request to <siteURL>/_vti_bin/client.svc and
// returns the response's elements after the first, which holds ErrorInfo. A
// CSOM error is returned as an error even though the HTTP request succeeds.
func csomProcessQuery(ctx context.Context, runner *m365.Runner, siteURL, actions, objectPaths string) ([]json.RawMessage, error) {
	body := `<Request AddExpandoFieldTypeSuffix="true" SchemaVersion="15.0.0.0" LibraryVersion="16.0.0.0" ` +
		`ApplicationName="terraform-provider-sharepoint" xmlns="http://schemas.microsoft.com/sharepoint/clientquery/2009">` +
		`<Actions>` + actions + `</Actions><ObjectPaths>` + objectPaths + `</ObjectPaths></Request>`
	out, err := runner.Request(ctx, "post", strings.TrimRight(siteURL, "/")+"/_vti_bin/client.svc/ProcessQuery",
		[]byte(body), map[string]string{"content-type": "text/xml", "accept": "application/json"})
	if err != nil {
		return nil, err
	}
	return parseCSOMResponse(out)
}

// parseCSOMResponse checks a ProcessQuery response for ErrorInfo.
func parseCSOMResponse(out []byte) ([]json.RawMessage, error) {
	var parts []json.RawMessage
	if err := json.Unmarshal(out, &parts); err != nil || len(parts) == 0 {
		return nil, fmt.Errorf("unexpected CSOM response: %s", out)
	}
	var head struct {
		ErrorInfo *struct {
			ErrorMessage  string `json:"ErrorMessage"`
			ErrorTypeName string `json:"ErrorTypeName"`
		} `json:"ErrorInfo"`
	}
	if err := json.Unmarshal(parts[0], &head); err != nil {
		return nil, fmt.Errorf("unexpected CSOM response: %s", out)
	}
	if head.ErrorInfo != nil {
		return nil, fmt.Errorf("%s (%s)", head.ErrorInfo.ErrorMessage, head.ErrorInfo.ErrorTypeName)
	}
	return parts[1:], nil
}

// xmlText escapes s for use as XML text.
func xmlText(s string) string {
	var b bytes.Buffer
	_ = xml.EscapeText(&b, []byte(s))
	return b.String()
}

// tenantAdminURL returns the SharePoint admin site's URL, e.g.
// https://contoso-admin.sharepoint.com for https://contoso.sharepoint.com.
func tenantAdminURL(ctx context.Context, runner *m365.Runner) (string, error) {
	root, err := tenantRootURL(ctx, runner)
	if err != nil {
		return "", err
	}
	u, err := url.Parse(root)
	if err != nil {
		return "", fmt.Errorf("parsing SharePoint root URL %q: %w", root, err)
	}
	tenant, domain, ok := strings.Cut(u.Host, ".")
	if !ok {
		return "", fmt.Errorf("unexpected SharePoint root URL %q", root)
	}
	return fmt.Sprintf("%s://%s-admin.%s", u.Scheme, tenant, domain), nil
}

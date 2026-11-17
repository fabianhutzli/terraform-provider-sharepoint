package sharepoint

import (
	"context"
	"encoding/json"
	"fmt"
	"strings"
	"time"

	"github.com/fabianhutzli/terraform-provider-sharepoint/internal/m365"
)

// fetchWebTitle calls spo web get to read the root web's Title. spo site get
// calls /_api/site (SPSite), which has no Title property; Title is on /_api/web (SPWeb).
func fetchWebTitle(ctx context.Context, runner *m365.Runner, siteURL string) (string, error) {
	webJSON, err := runner.Run(ctx, "spo", "web", "get", "--url", siteURL)
	if err != nil {
		return "", err
	}
	var web struct {
		Title string `json:"Title"`
	}
	if err := json.Unmarshal(webJSON, &web); err != nil {
		return "", err
	}
	return web.Title, nil
}

// resolveHubSiteGUID fetches the hub site's registration GUID by calling spo site get
// on its URL and returning the HubSiteId field. For a registered hub site, HubSiteId
// equals the site collection GUID, which is the value that spo site hubsite connect
// expects as its --id argument.
func resolveHubSiteGUID(ctx context.Context, runner *m365.Runner, hubSiteURL string) (string, error) {
	siteJSON, err := runner.Run(ctx, "spo", "site", "get", "--url", hubSiteURL)
	if err != nil {
		return "", fmt.Errorf("failed to get hub site %q: %w", hubSiteURL, err)
	}
	var site struct {
		HubSiteId string `json:"HubSiteId"`
	}
	if err := json.Unmarshal(siteJSON, &site); err != nil {
		return "", fmt.Errorf("failed to parse hub site response: %w", err)
	}
	if site.HubSiteId == "" {
		return "", fmt.Errorf("site %q is not registered as a hub site (HubSiteId is empty)", hubSiteURL)
	}
	return m365.NormalizeGUID(site.HubSiteId), nil
}

// waitForSite polls `spo site get --url <url>` until the site collection is
// provisioned and queryable, until the context's deadline (the resource's
// create timeout) or for 3 minutes without one. CLI v11's `spo site add` only ever returns the
// new site's URL as a bare string (never the full site object), and no
// longer accepts --wait for CommunicationSite/TeamSite, so callers must poll
// separately once the add command returns.
func waitForSite(ctx context.Context, runner *m365.Runner, url string) ([]byte, error) {
	const interval = 5 * time.Second
	deadline := waitDeadline(ctx, 3*time.Minute)
	var lastErr error
	for {
		siteJSON, err := runner.Run(ctx, "spo", "site", "get", "--url", url)
		if err == nil {
			if err := waitForDefaultGroupNames(ctx, runner, url); err != nil {
				return nil, err
			}
			return siteJSON, nil
		}
		lastErr = err
		if !m365.IsNotFound(err) || time.Now().After(deadline) {
			return nil, fmt.Errorf("site %q did not become available: %w", url, lastErr)
		}
		select {
		case <-ctx.Done():
			return nil, ctx.Err()
		case <-time.After(interval):
		}
	}
}

// waitForDefaultGroupNames waits until SharePoint has named a new site's
// default groups after its title. The groups exist as soon as the site does,
// but for about half a minute they're named after a placeholder title, such as
// "Besitzer von Website". Until then, sharepoint_site_associated_groups returns
// those names, and a resource that refers to a group by its final name fails
// with "group not found".
//
// SharePoint leaves characters out of group names that a title may contain,
// so for some titles the names never match. The wait then ends after
// groupNamingTimeout without an error, as it does if the groups can't be read.
func waitForDefaultGroupNames(ctx context.Context, runner *m365.Runner, siteURL string) error {
	const (
		groupNamingTimeout = 2 * time.Minute
		interval           = 5 * time.Second
	)
	deadline := time.Now().Add(groupNamingTimeout)
	for !defaultGroupsNamed(ctx, runner, siteURL) && time.Now().Before(deadline) {
		select {
		case <-ctx.Done():
			return ctx.Err()
		case <-time.After(interval):
		}
	}
	return nil
}

// defaultGroupsNamed reports whether the owners, members and visitors groups
// of a site all exist and have the site's title in their names.
func defaultGroupsNamed(ctx context.Context, runner *m365.Runner, siteURL string) bool {
	out, err := runner.Request(ctx, "get", strings.TrimRight(siteURL, "/")+"/_api/web"+
		"?$select=Title,AssociatedOwnerGroup/Title,AssociatedMemberGroup/Title,AssociatedVisitorGroup/Title"+
		"&$expand=AssociatedOwnerGroup,AssociatedMemberGroup,AssociatedVisitorGroup", nil, nil)
	if err != nil {
		return false
	}
	type group struct {
		Title string `json:"Title"`
	}
	var web struct {
		Title                  string `json:"Title"`
		AssociatedOwnerGroup   *group `json:"AssociatedOwnerGroup"`
		AssociatedMemberGroup  *group `json:"AssociatedMemberGroup"`
		AssociatedVisitorGroup *group `json:"AssociatedVisitorGroup"`
	}
	if err := json.Unmarshal(out, &web); err != nil {
		return false
	}
	var names []string
	for _, g := range []*group{web.AssociatedOwnerGroup, web.AssociatedMemberGroup, web.AssociatedVisitorGroup} {
		if g == nil {
			return false
		}
		names = append(names, g.Title)
	}
	return groupNamesHaveTitle(web.Title, names)
}

// groupNamesHaveTitle reports whether every name contains title.
func groupNamesHaveTitle(title string, names []string) bool {
	if title == "" {
		return false
	}
	for _, name := range names {
		if !strings.Contains(name, title) {
			return false
		}
	}
	return true
}

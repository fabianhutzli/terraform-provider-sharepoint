package sharepoint

import (
	"context"
	"encoding/json"
	"fmt"
	"strings"
	"time"

	"github.com/fabianhutzli/terraform-provider-sharepoint/internal/m365"
	"github.com/hashicorp/terraform-plugin-framework/resource"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/planmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/stringplanmodifier"
	"github.com/hashicorp/terraform-plugin-framework/types"
)

var _ resource.Resource = &SiteScriptSafeDomainResource{}
var _ resource.ResourceWithImportState = &SiteScriptSafeDomainResource{}

// SiteScriptSafeDomainResource allows embedding content from a domain on a
// site collection (HTML Field Security).
type SiteScriptSafeDomainResource struct {
	runner *m365.Runner
}

// NewSiteScriptSafeDomainResource returns a new
// sharepoint_site_script_safe_domain resource.
func NewSiteScriptSafeDomainResource() resource.Resource {
	return &SiteScriptSafeDomainResource{}
}

type SiteScriptSafeDomainModel struct {
	ID      types.String `tfsdk:"id"`
	SiteURL types.String `tfsdk:"site_url"`
	Domain  types.String `tfsdk:"domain"`
}

// Metadata sets the resource type name.
func (r *SiteScriptSafeDomainResource) Metadata(_ context.Context, req resource.MetadataRequest, resp *resource.MetadataResponse) {
	resp.TypeName = req.ProviderTypeName + "_site_script_safe_domain"
}

// Schema defines the resource's Terraform schema.
func (r *SiteScriptSafeDomainResource) Schema(_ context.Context, _ resource.SchemaRequest, resp *resource.SchemaResponse) {
	resp.Schema = schema.Schema{
		Description: "Allows contributors to embed content (iframes) from a domain on a site collection, the list in Site settings > " +
			"HTML Field Security (Site.CustomScriptSafeDomains). It adds one domain and leaves the others, including SharePoint's " +
			"defaults such as youtube.com, alone. Destroying it removes the domain again. Works on sites that don't allow custom script.",
		Attributes: map[string]schema.Attribute{
			"id": schema.StringAttribute{
				Computed:      true,
				Description:   "Composite resource ID: <site_url>|<domain>.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.UseStateForUnknown()},
			},
			"site_url": schema.StringAttribute{
				Required:      true,
				Description:   "Full URL of the site collection, e.g. https://contoso.sharepoint.com/sites/hr.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.RequiresReplace()},
			},
			"domain": schema.StringAttribute{
				Required:      true,
				Description:   "Domain to allow, without a scheme or path, e.g. media.contoso.com.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.RequiresReplace()},
			},
		},
	}
}

// Configure receives the shared *m365.Runner from the provider.
func (r *SiteScriptSafeDomainResource) Configure(_ context.Context, req resource.ConfigureRequest, resp *resource.ConfigureResponse) {
	r.runner = runnerFromProviderData(req.ProviderData, &resp.Diagnostics)
}

// Create adds the domain unless it is already allowed.
func (r *SiteScriptSafeDomainResource) Create(ctx context.Context, req resource.CreateRequest, resp *resource.CreateResponse) {
	var plan SiteScriptSafeDomainModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	if resp.Diagnostics.HasError() {
		return
	}
	siteURL, domain := plan.SiteURL.ValueString(), plan.Domain.ValueString()
	found, err := safeDomainExists(ctx, r.runner, siteURL, domain)
	if err != nil {
		resp.Diagnostics.AddError("Failed to read safe domains", err.Error())
		return
	}
	if !found {
		if err := addSafeDomain(ctx, r.runner, siteURL, domain); err != nil {
			resp.Diagnostics.AddError("Failed to add safe domain", err.Error())
			return
		}
	}
	plan.ID = types.StringValue(siteURL + "|" + domain)
	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// Read removes the resource from state when the domain is no longer allowed.
func (r *SiteScriptSafeDomainResource) Read(ctx context.Context, req resource.ReadRequest, resp *resource.ReadResponse) {
	var state SiteScriptSafeDomainModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}
	found, err := safeDomainExists(ctx, r.runner, state.SiteURL.ValueString(), state.Domain.ValueString())
	if m365.IsNotFound(err) || (err == nil && !found) {
		resp.State.RemoveResource(ctx)
		return
	}
	if err != nil {
		resp.Diagnostics.AddError("Failed to read safe domains", err.Error())
		return
	}
	resp.Diagnostics.Append(resp.State.Set(ctx, state)...)
}

// Update is never called: every configurable attribute requires replacement.
func (r *SiteScriptSafeDomainResource) Update(_ context.Context, _ resource.UpdateRequest, resp *resource.UpdateResponse) {
	resp.Diagnostics.AddError("Update not supported", "All sharepoint_site_script_safe_domain attributes require replacement.")
}

// Delete removes the domain.
func (r *SiteScriptSafeDomainResource) Delete(ctx context.Context, req resource.DeleteRequest, resp *resource.DeleteResponse) {
	var state SiteScriptSafeDomainModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}
	url := fmt.Sprintf("%s/_api/site/CustomScriptSafeDomains/GetByDomainName('%s')/DeleteObject",
		strings.TrimRight(state.SiteURL.ValueString(), "/"), strings.ReplaceAll(state.Domain.ValueString(), "'", "''"))
	if _, err := r.runner.Request(ctx, "post", url, nil, nil); err != nil && !alreadyRemoved(ctx, r.runner, err, siteGetArgs(state.SiteURL.ValueString())...) {
		resp.Diagnostics.AddError("Failed to remove safe domain", err.Error())
	}
}

// ImportState imports by "<site_url>|<domain>".
func (r *SiteScriptSafeDomainResource) ImportState(ctx context.Context, req resource.ImportStateRequest, resp *resource.ImportStateResponse) {
	siteURL, domain, err := splitImportID(req.ID, "domain")
	if err != nil {
		resp.Diagnostics.AddError("Invalid import ID", err.Error())
		return
	}
	resp.Diagnostics.Append(resp.State.Set(ctx, SiteScriptSafeDomainModel{
		ID:      types.StringValue(siteURL + "|" + domain),
		SiteURL: types.StringValue(siteURL),
		Domain:  types.StringValue(domain),
	})...)
}

// safeDomainExists reports whether a domain is among the site collection's
// safe domains. They are read with CSOM: REST returns the collection's items
// without their names.
// addSafeDomain adds domain to the site's safe domains and checks that it
// stays there. On a site that is still being set up, SharePoint can answer the
// add with a 404, or accept the domain and then lose it: something else saves
// the site at the same time, such as a site design or the hub's join design,
// with the domains it read before. So the domain is added again until it
// stays, for up to safeDomainTimeout.
func addSafeDomain(ctx context.Context, runner *m365.Runner, siteURL, domain string) error {
	const (
		safeDomainTimeout = 2 * time.Minute
		settle            = 10 * time.Second
	)
	body, _ := json.Marshal(map[string]any{"parameters": map[string]string{"DomainName": domain}})
	deadline := time.Now().Add(safeDomainTimeout)
	for {
		_, addErr := runner.Request(ctx, "post", strings.TrimRight(siteURL, "/")+"/_api/site/CustomScriptSafeDomains/Create", body, nil)
		if addErr != nil && (!m365.IsNotFound(addErr) || time.Now().After(deadline)) {
			return addErr
		}
		select {
		case <-ctx.Done():
			return ctx.Err()
		case <-time.After(settle):
		}
		if addErr != nil {
			continue
		}
		found, err := safeDomainExists(ctx, runner, siteURL, domain)
		if err != nil {
			return fmt.Errorf("reading the safe domains after adding %q: %w", domain, err)
		}
		if found {
			return nil
		}
		if time.Now().After(deadline) {
			return fmt.Errorf("SharePoint accepted %q, but it kept disappearing from the site's safe domains for %s", domain, safeDomainTimeout)
		}
	}
}

func safeDomainExists(ctx context.Context, runner *m365.Runner, siteURL, domain string) (bool, error) {
	parts, err := csomProcessQuery(ctx, runner, siteURL,
		`<Query Id="10" ObjectPathId="3"><Query SelectAllProperties="true"><Properties /></Query><ChildItemQuery SelectAllProperties="true"><Properties /></ChildItemQuery></Query>`,
		csomWebPaths+`<Property Id="3" ParentId="1" Name="CustomScriptSafeDomains" />`)
	if err != nil {
		return false, err
	}
	if len(parts) == 0 {
		return false, fmt.Errorf("empty CSOM response")
	}
	var collection struct {
		Items []string `json:"_Child_Items_"`
	}
	if err := json.Unmarshal(parts[len(parts)-1], &collection); err != nil {
		return false, fmt.Errorf("parsing safe domains: %w", err)
	}
	for _, d := range collection.Items {
		if strings.EqualFold(d, domain) {
			return true, nil
		}
	}
	return false, nil
}

package sharepoint

import (
	"context"
	"encoding/json"
	"fmt"
	"strings"
	"time"

	"github.com/fabianhutzli/terraform-provider-sharepoint/internal/m365"
	"github.com/hashicorp/terraform-plugin-framework-timeouts/resource/timeouts"
	"github.com/hashicorp/terraform-plugin-framework-validators/stringvalidator"
	"github.com/hashicorp/terraform-plugin-framework/resource"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/boolplanmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/int64default"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/int64planmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/planmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/stringdefault"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/stringplanmodifier"
	"github.com/hashicorp/terraform-plugin-framework/schema/validator"
	"github.com/hashicorp/terraform-plugin-framework/types"
)

var _ resource.Resource = &HubSiteResource{}
var _ resource.ResourceWithImportState = &HubSiteResource{}

// HubSiteResource manages a SharePoint Online Communication Site registered
// as a Hub Site.
type HubSiteResource struct {
	runner *m365.Runner
}

// NewHubSiteResource returns a new sharepoint_hub_site resource.
func NewHubSiteResource() resource.Resource {
	return &HubSiteResource{}
}

type HubSiteModel struct {
	ID                   types.String   `tfsdk:"id"`
	Title                types.String   `tfsdk:"title"`
	URL                  types.String   `tfsdk:"url"`
	Owner                types.String   `tfsdk:"owner"`
	Lcid                 types.Int64    `tfsdk:"lcid"`
	SiteDesign           types.String   `tfsdk:"site_design"`
	TimeZoneID           types.Int64    `tfsdk:"time_zone_id"`
	RequiresJoinApproval types.Bool     `tfsdk:"requires_join_approval"`
	HubLogoURL           types.String   `tfsdk:"hub_logo_url"`
	SiteDesignID         types.String   `tfsdk:"site_design_id"`
	SiteID               types.String   `tfsdk:"site_id"`
	HubSiteID            types.String   `tfsdk:"hub_site_id"`
	Timeouts             timeouts.Value `tfsdk:"timeouts"`
}

// Metadata sets the resource type name.
func (r *HubSiteResource) Metadata(_ context.Context, req resource.MetadataRequest, resp *resource.MetadataResponse) {
	resp.TypeName = req.ProviderTypeName + "_hub_site"
}

// Schema defines the resource's Terraform schema.
func (r *HubSiteResource) Schema(ctx context.Context, _ resource.SchemaRequest, resp *resource.SchemaResponse) {
	resp.Schema = schema.Schema{
		Description: "Creates a SharePoint Online Communication Site and registers it as a Hub Site using the M365 CLI (m365 spo site add + m365 spo hubsite register). Deleting it deletes the site permanently, without the recycle bin, and changing url or lcid replaces it the same way. Protect sites that hold content with lifecycle { prevent_destroy = true }.",
		Attributes: map[string]schema.Attribute{
			"id": schema.StringAttribute{
				Computed:      true,
				Description:   "Site collection GUID (same as site_id).",
				PlanModifiers: []planmodifier.String{stringplanmodifier.UseStateForUnknown()},
			},
			"title": schema.StringAttribute{
				Required:    true,
				Description: "Display name of the hub site.",
			},
			"url": schema.StringAttribute{
				Required:      true,
				Description:   "Full URL of the site, e.g. https://contoso.sharepoint.com/sites/hub.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.RequiresReplace()},
			},
			"owner": schema.StringAttribute{
				Required:    true,
				Description: "UPN of the site owner, e.g. admin@contoso.onmicrosoft.com. Required in App-Only context because there is no user identity. Only used when the site is created; changing it later doesn't change the site's owner.",
			},
			"lcid": schema.Int64Attribute{
				Optional:      true,
				Computed:      true,
				Default:       int64default.StaticInt64(1033),
				Description:   "Locale ID for the default site language (1033=en-US, 1031=de-DE, 1036=fr-FR, 1040=it-IT). SharePoint can't change a site's language, so changing this replaces the site.",
				PlanModifiers: []planmodifier.Int64{int64planmodifier.RequiresReplace()},
			},
			"site_design": schema.StringAttribute{
				Optional:    true,
				Computed:    true,
				Default:     stringdefault.StaticString("Topic"),
				Description: "Communication site design template: Blank, Showcase, or Topic. Only used when the site is created; changing it later has no effect.",
				Validators:  []validator.String{stringvalidator.OneOf("Blank", "Showcase", "Topic")},
			},
			"time_zone_id": schema.Int64Attribute{
				Optional:    true,
				Computed:    true,
				Description: "SharePoint time zone ID. Only used when the site is created; changing it later has no effect.",
			},
			"requires_join_approval": schema.BoolAttribute{
				Optional:      true,
				Computed:      true,
				Description:   "When true, sites must be approved before they can join this hub. Unset, the hub's current setting is only recorded.",
				PlanModifiers: []planmodifier.Bool{boolplanmodifier.UseStateForUnknown()},
			},
			"hub_logo_url": schema.StringAttribute{
				Optional:    true,
				Computed:    true,
				Description: "Absolute URL of the logo image shown in the hub navigation bar.",
			},
			"site_design_id": schema.StringAttribute{
				Optional: true,
				Computed: true,
				Description: "ID of a site design (sharepoint_site_design) that SharePoint applies to every site joining the hub. " +
					"An empty string clears it. Unset, the hub's current design is only recorded. Note that it runs the design on " +
					"each joining site, so don't also apply it with sharepoint_site_design_apply.",
				Validators:    []validator.String{stringvalidator.Any(stringvalidator.RegexMatches(guidPattern, "must be a GUID"), stringvalidator.OneOf(""))},
				PlanModifiers: []planmodifier.String{stringplanmodifier.UseStateForUnknown()},
			},
			"site_id": schema.StringAttribute{
				Computed:      true,
				Description:   "SharePoint site collection GUID.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.UseStateForUnknown()},
			},
			"hub_site_id": schema.StringAttribute{
				Computed:      true,
				Description:   "GUID assigned to this site by the hub registration.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.UseStateForUnknown()},
			},
		},
		Blocks: map[string]schema.Block{
			"timeouts": timeouts.Block(ctx, timeouts.Opts{Create: true}),
		},
	}
}

// Configure receives the shared *m365.Runner from the provider.
func (r *HubSiteResource) Configure(_ context.Context, req resource.ConfigureRequest, resp *resource.ConfigureResponse) {
	if req.ProviderData == nil {
		return
	}
	runner, ok := req.ProviderData.(*m365.Runner)
	if !ok {
		resp.Diagnostics.AddError("Unexpected provider data type",
			fmt.Sprintf("expected *m365.Runner, got %T", req.ProviderData))
		return
	}
	r.runner = runner
}

// ---- Create ----

// Create creates the site via "m365 spo site add" (if it doesn't already
// exist) and registers it as a hub site via "m365 spo hubsite register".
func (r *HubSiteResource) Create(ctx context.Context, req resource.CreateRequest, resp *resource.CreateResponse) {
	var plan HubSiteModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	if resp.Diagnostics.HasError() {
		return
	}

	timeout, diags := plan.Timeouts.Create(ctx, defaultSiteCreateTimeout)
	resp.Diagnostics.Append(diags...)
	if resp.Diagnostics.HasError() {
		return
	}
	ctx, cancel := context.WithTimeout(ctx, timeout)
	defer cancel()

	siteURL := plan.URL.ValueString()

	// Check whether the site already exists before attempting creation.
	siteJSON, err := r.runner.Run(ctx, "spo", "site", "get", "--url", siteURL)
	if err != nil && !m365.IsNotFound(err) {
		resp.Diagnostics.AddError("Failed to check hub site existence", err.Error())
		return
	}

	if m365.IsNotFound(err) {
		createArgs := []string{
			"spo", "site", "add",
			"--type", "CommunicationSite",
			"--title", plan.Title.ValueString(),
			"--url", siteURL,
			"--owners", plan.Owner.ValueString(),
			"--lcid", fmt.Sprintf("%d", plan.Lcid.ValueInt64()),
			"--siteDesign", plan.SiteDesign.ValueString(),
		}
		if !plan.TimeZoneID.IsNull() && !plan.TimeZoneID.IsUnknown() && plan.TimeZoneID.ValueInt64() > 0 {
			createArgs = append(createArgs, "--timeZone", fmt.Sprintf("%d", plan.TimeZoneID.ValueInt64()))
		}
		// spo site add only returns the new site's URL; poll spo site get until the
		// site collection finishes provisioning and is queryable.
		if _, err := r.runner.Run(ctx, createArgs...); err != nil {
			resp.Diagnostics.AddError("Hub site creation failed", err.Error())
			return
		}
		siteJSON, err = waitForSite(ctx, r.runner, siteURL)
		if err != nil {
			resp.Diagnostics.AddError("Hub site did not become available after creation", err.Error())
			return
		}
	}

	var site hubSiteGetResponse
	if err := json.Unmarshal(siteJSON, &site); err != nil {
		resp.Diagnostics.AddError("Failed to parse site response",
			fmt.Sprintf("%s\nJSON: %s", err.Error(), string(siteJSON)))
		return
	}

	siteID := m365.NormalizeGUID(site.Id)

	// Register as hub site if not already.
	var hubSiteID string
	if !site.IsHubSite {
		var hubJSON []byte
		err := retryTransientProvisioning(ctx, 2*time.Minute, func() error {
			var rerr error
			hubJSON, rerr = r.runner.Run(ctx, "spo", "hubsite", "register", "--siteUrl", siteURL)
			return rerr
		})
		if err != nil {
			resp.Diagnostics.AddError("Hub site registration failed", err.Error())
			return
		}
		var hub hubSiteRegisterResponse
		if err := json.Unmarshal(hubJSON, &hub); err != nil {
			resp.Diagnostics.AddError("Failed to parse hub registration response",
				fmt.Sprintf("%s\nJSON: %s", err.Error(), string(hubJSON)))
			return
		}
		hubSiteID = m365.NormalizeGUID(hub.ID)
	} else {
		hubSiteID = m365.NormalizeGUID(site.HubSiteId)
	}

	// Apply hub site properties (logo, join approval, site design).
	if err := r.applyHubSiteSettings(ctx, hubSiteID, &plan); err != nil {
		resp.Diagnostics.AddError("Failed to configure hub site properties", err.Error())
		return
	}
	hub, err := fetchHubSite(ctx, r.runner, hubSiteID)
	if err != nil {
		resp.Diagnostics.AddError("Failed to read hub site settings", err.Error())
		return
	}
	current := HubSiteModel{
		RequiresJoinApproval: types.BoolValue(hub.RequiresJoinApproval),
		SiteDesignID:         types.StringValue(hubDesignID(hub.SiteDesignId)),
	}
	if err := r.applyHubProperties(ctx, hubSiteID, &plan, &current); err != nil {
		resp.Diagnostics.AddError("Failed to configure hub site properties", err.Error())
		return
	}
	if plan.SiteDesignID.IsUnknown() || plan.SiteDesignID.IsNull() {
		plan.SiteDesignID = current.SiteDesignID
	}
	if plan.RequiresJoinApproval.IsUnknown() || plan.RequiresJoinApproval.IsNull() {
		plan.RequiresJoinApproval = current.RequiresJoinApproval
	}

	plan.SiteID = types.StringValue(siteID)
	plan.HubSiteID = types.StringValue(hubSiteID)
	plan.ID = types.StringValue(siteID)
	if plan.HubLogoURL.IsNull() || plan.HubLogoURL.IsUnknown() {
		plan.HubLogoURL = types.StringValue("")
	}
	if plan.TimeZoneID.IsNull() || plan.TimeZoneID.IsUnknown() {
		plan.TimeZoneID = types.Int64Value(0)
	}

	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// ---- Read ----

// Read runs "m365 spo site get" to refresh state.
func (r *HubSiteResource) Read(ctx context.Context, req resource.ReadRequest, resp *resource.ReadResponse) {
	var state HubSiteModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}

	siteJSON, err := r.runner.Run(ctx, "spo", "site", "get", "--url", state.URL.ValueString())
	if m365.IsNotFound(err) {
		resp.State.RemoveResource(ctx)
		return
	}
	if err != nil {
		resp.Diagnostics.AddError("Failed to read hub site", err.Error())
		return
	}

	var site hubSiteGetResponse
	if err := json.Unmarshal(siteJSON, &site); err != nil {
		resp.Diagnostics.AddError("Failed to parse site response",
			fmt.Sprintf("%s\nJSON: %s", err.Error(), string(siteJSON)))
		return
	}

	state.SiteID = types.StringValue(m365.NormalizeGUID(site.Id))
	state.HubSiteID = types.StringValue(m365.NormalizeGUID(site.HubSiteId))
	state.ID = types.StringValue(m365.NormalizeGUID(site.Id))
	// spo site get calls /_api/site which has no Title; fetch it from /_api/web.
	if webTitle, err := fetchWebTitle(ctx, r.runner, state.URL.ValueString()); err == nil && webTitle != "" {
		state.Title = types.StringValue(webTitle)
	}

	// The hub registration's own settings, which changes outside Terraform can
	// also affect.
	if site.IsHubSite {
		hub, err := fetchHubSite(ctx, r.runner, state.HubSiteID.ValueString())
		if err != nil {
			resp.Diagnostics.AddError("Failed to read hub site settings", err.Error())
			return
		}
		state.RequiresJoinApproval = types.BoolValue(hub.RequiresJoinApproval)
		state.SiteDesignID = types.StringValue(hubDesignID(hub.SiteDesignId))
		if !state.HubLogoURL.IsNull() {
			state.HubLogoURL = types.StringValue(hub.LogoUrl)
		}
	}

	resp.Diagnostics.Append(resp.State.Set(ctx, state)...)
}

// ---- Update ----

// Update runs "m365 spo web set" to rename the site and "m365 spo hubsite
// set" to update hub site properties (e.g. the logo URL).
func (r *HubSiteResource) Update(ctx context.Context, req resource.UpdateRequest, resp *resource.UpdateResponse) {
	var plan, state HubSiteModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}

	if !plan.Title.Equal(state.Title) {
		if err := r.runner.Exec(ctx, "spo", "web", "set",
			"--url", state.URL.ValueString(),
			"--title", plan.Title.ValueString(),
		); err != nil {
			resp.Diagnostics.AddError("Failed to update hub site title", err.Error())
			return
		}
	}

	if !plan.HubLogoURL.Equal(state.HubLogoURL) {
		if err := r.applyHubSiteSettings(ctx, state.HubSiteID.ValueString(), &plan); err != nil {
			resp.Diagnostics.AddError("Failed to update hub site properties", err.Error())
			return
		}
	}
	if err := r.applyHubProperties(ctx, state.HubSiteID.ValueString(), &plan, &state); err != nil {
		resp.Diagnostics.AddError("Failed to update hub site properties", err.Error())
		return
	}

	plan.ID = state.ID
	plan.SiteID = state.SiteID
	plan.HubSiteID = state.HubSiteID
	// Computed optional fields that are not set in config arrive as Unknown in the
	// plan; carry the current state value forward so the provider never returns Unknown.
	if plan.HubLogoURL.IsNull() || plan.HubLogoURL.IsUnknown() {
		plan.HubLogoURL = state.HubLogoURL
	}
	if plan.TimeZoneID.IsNull() || plan.TimeZoneID.IsUnknown() {
		plan.TimeZoneID = state.TimeZoneID
	}
	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// ---- Delete ----

// Delete runs "m365 spo hubsite unregister" and "m365 spo site remove" to
// unregister and remove the hub site.
func (r *HubSiteResource) Delete(ctx context.Context, req resource.DeleteRequest, resp *resource.DeleteResponse) {
	var state HubSiteModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}

	if err := r.runner.Exec(ctx, "spo", "hubsite", "unregister",
		"--url", state.URL.ValueString(), "--force",
	); err != nil && !m365.IsNotFound(err) {
		resp.Diagnostics.AddError("Failed to unregister hub site", err.Error())
		return
	}

	if err := r.runner.Exec(ctx, "spo", "site", "remove",
		"--url", state.URL.ValueString(), "--permanent", "--force",
	); err != nil && !m365.IsNotFound(err) {
		resp.Diagnostics.AddError("Failed to remove hub site", err.Error())
	}
}

// ---- Import ----

// ImportState imports an existing hub site by its URL, recording the
// attributes Read doesn't refresh.
func (r *HubSiteResource) ImportState(ctx context.Context, req resource.ImportStateRequest, resp *resource.ImportStateResponse) {
	siteURL, err := siteURLFromImportID(req.ID)
	if err != nil {
		resp.Diagnostics.AddError("Invalid import ID", err.Error())
		return
	}
	if r.runner == nil {
		resp.Diagnostics.AddError("Provider not configured", "The provider must be configured before resources can be imported.")
		return
	}

	site, err := fetchTenantSite(ctx, r.runner, siteURL)
	if err != nil {
		resp.Diagnostics.AddError("Failed to read site", err.Error())
		return
	}
	if !site.IsHubSite {
		resp.Diagnostics.AddError("Cannot import site",
			"This site is not registered as a hub site; import it as sharepoint_site or sharepoint_associated_site instead.")
		return
	}
	hub, err := fetchHubSite(ctx, r.runner, m365.NormalizeGUID(site.HubSiteId))
	if err != nil {
		resp.Diagnostics.AddError("Failed to read hub site", err.Error())
		return
	}
	state, err := site.hubSiteModel(siteURL, hub)
	if err != nil {
		resp.Diagnostics.AddError("Cannot import site", err.Error())
		return
	}
	resp.Diagnostics.Append(resp.State.Set(ctx, state)...)
}

// ---- helpers ----

// applyHubProperties sets requires_join_approval and site_design_id where the
// plan differs from current, through tenant CSOM on the SharePoint admin site:
// spo hubsite set supports neither.
func (r *HubSiteResource) applyHubProperties(ctx context.Context, hubSiteID string, plan, current *HubSiteModel) error {
	var actions strings.Builder
	if !plan.RequiresJoinApproval.IsUnknown() && !plan.RequiresJoinApproval.IsNull() && !plan.RequiresJoinApproval.Equal(current.RequiresJoinApproval) {
		fmt.Fprintf(&actions, `<SetProperty Id="13" ObjectPathId="10" Name="RequiresJoinApproval"><Parameter Type="Boolean">%t</Parameter></SetProperty>`, plan.RequiresJoinApproval.ValueBool())
	}
	if !plan.SiteDesignID.IsUnknown() && !plan.SiteDesignID.IsNull() && !strings.EqualFold(plan.SiteDesignID.ValueString(), current.SiteDesignID.ValueString()) {
		design := plan.SiteDesignID.ValueString()
		if design == "" {
			design = emptyGUID
		}
		fmt.Fprintf(&actions, `<SetProperty Id="14" ObjectPathId="10" Name="SiteDesignId"><Parameter Type="Guid">{%s}</Parameter></SetProperty>`, xmlText(design))
	}
	if actions.Len() == 0 {
		return nil
	}
	adminURL, err := tenantAdminURL(ctx, r.runner)
	if err != nil {
		return err
	}
	actions.WriteString(`<Method Name="Update" Id="16" ObjectPathId="10" />`)
	_, err = csomProcessQuery(ctx, r.runner, adminURL,
		`<ObjectPath Id="9" ObjectPathId="8" /><ObjectPath Id="11" ObjectPathId="10" />`+actions.String(),
		`<Constructor Id="8" TypeId="{268004ae-ef6b-4e9b-8425-127220d84719}" />`+
			fmt.Sprintf(`<Method Id="10" ParentId="8" Name="GetHubSitePropertiesById"><Parameters><Parameter Type="Guid">%s</Parameter></Parameters></Method>`, xmlText(hubSiteID)))
	return err
}

// hubDesignID returns a hub's site design ID, or "" for none.
func hubDesignID(id string) string {
	id = m365.NormalizeGUID(id)
	if id == emptyGUID {
		return ""
	}
	return strings.ToLower(id)
}

// applyHubSiteSettings calls spo hubsite set to set the logo when there is one.
func (r *HubSiteResource) applyHubSiteSettings(ctx context.Context, hubSiteID string, plan *HubSiteModel) error {
	if plan.HubLogoURL.IsNull() || plan.HubLogoURL.ValueString() == "" {
		return nil
	}
	return r.runner.Exec(ctx,
		"spo", "hubsite", "set",
		"--id", hubSiteID,
		"--logoUrl", plan.HubLogoURL.ValueString(),
	)
}

// hubSiteGetResponse matches the JSON returned by `m365 spo site get`.
type hubSiteGetResponse struct {
	Id        string `json:"Id"`
	Url       string `json:"Url"`
	Title     string `json:"Title"`
	HubSiteId string `json:"HubSiteId"`
	IsHubSite bool   `json:"IsHubSite"`
}

// hubSiteRegisterResponse matches the JSON returned by `m365 spo hubsite register`.
type hubSiteRegisterResponse struct {
	ID      string `json:"ID"`
	SiteId  string `json:"SiteId"`
	SiteUrl string `json:"SiteUrl"`
	Title   string `json:"Title"`
}

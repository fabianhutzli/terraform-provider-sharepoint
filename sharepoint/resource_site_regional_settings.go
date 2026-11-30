package sharepoint

import (
	"context"
	"encoding/json"
	"fmt"
	"strings"

	"github.com/fabianhutzli/terraform-provider-sharepoint/internal/m365"
	"github.com/hashicorp/terraform-plugin-framework/diag"
	"github.com/hashicorp/terraform-plugin-framework/path"
	"github.com/hashicorp/terraform-plugin-framework/resource"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/int64planmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/planmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/stringplanmodifier"
	"github.com/hashicorp/terraform-plugin-framework/types"
)

var _ resource.Resource = &SiteRegionalSettingsResource{}
var _ resource.ResourceWithImportState = &SiteRegionalSettingsResource{}

// SiteRegionalSettingsResource manages a site's locale and time zone.
type SiteRegionalSettingsResource struct {
	runner *m365.Runner
}

// NewSiteRegionalSettingsResource returns a new
// sharepoint_site_regional_settings resource.
func NewSiteRegionalSettingsResource() resource.Resource {
	return &SiteRegionalSettingsResource{}
}

type SiteRegionalSettingsModel struct {
	ID         types.String `tfsdk:"id"`
	WebURL     types.String `tfsdk:"web_url"`
	LocaleID   types.Int64  `tfsdk:"locale_id"`
	TimeZoneID types.Int64  `tfsdk:"time_zone_id"`
}

// Metadata sets the resource type name.
func (r *SiteRegionalSettingsResource) Metadata(_ context.Context, req resource.MetadataRequest, resp *resource.MetadataResponse) {
	resp.TypeName = req.ProviderTypeName + "_site_regional_settings"
}

// Schema defines the resource's Terraform schema.
func (r *SiteRegionalSettingsResource) Schema(_ context.Context, _ resource.SchemaRequest, resp *resource.SchemaResponse) {
	resp.Schema = schema.Schema{
		Description: "Manages a site's regional settings: the locale, which sets date, time and number formats, and the time zone. " +
			"Unlike the site's language (lcid), both can be changed at any time. Settings left unset are only recorded. Destroying the " +
			"resource leaves the settings as they are. Don't also set them with a site script's setRegionalSettings action, or the two " +
			"overwrite each other.",
		Attributes: map[string]schema.Attribute{
			"id": schema.StringAttribute{
				Computed:      true,
				Description:   "The web URL.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.UseStateForUnknown()},
			},
			"web_url": schema.StringAttribute{
				Required:      true,
				Description:   "Full URL of the site, e.g. https://contoso.sharepoint.com/sites/hr.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.RequiresReplace()},
			},
			"locale_id": schema.Int64Attribute{
				Optional: true,
				Computed: true,
				Description: "Locale ID (LCID), e.g. 2055 for German (Switzerland), 4108 for French (Switzerland), 2064 for " +
					"Italian (Switzerland) or 1033 for English (United States).",
				PlanModifiers: []planmodifier.Int64{int64planmodifier.UseStateForUnknown()},
			},
			"time_zone_id": schema.Int64Attribute{
				Optional:      true,
				Computed:      true,
				Description:   "SharePoint time zone ID, e.g. 4 for (UTC+01:00) Amsterdam, Berlin, Bern, Rome, Stockholm, Vienna.",
				PlanModifiers: []planmodifier.Int64{int64planmodifier.UseStateForUnknown()},
			},
		},
	}
}

// Configure receives the shared *m365.Runner from the provider.
func (r *SiteRegionalSettingsResource) Configure(_ context.Context, req resource.ConfigureRequest, resp *resource.ConfigureResponse) {
	r.runner = runnerFromProviderData(req.ProviderData, &resp.Diagnostics)
}

// Create applies the configured settings.
func (r *SiteRegionalSettingsResource) Create(ctx context.Context, req resource.CreateRequest, resp *resource.CreateResponse) {
	var plan SiteRegionalSettingsModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	if resp.Diagnostics.HasError() {
		return
	}
	r.apply(ctx, &plan, SiteRegionalSettingsModel{}, resp.Diagnostics.AddError)
	if resp.Diagnostics.HasError() {
		return
	}
	plan.ID = plan.WebURL
	resp.Diagnostics.Append(r.read(ctx, &plan)...)
	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// Read records the site's current settings.
func (r *SiteRegionalSettingsResource) Read(ctx context.Context, req resource.ReadRequest, resp *resource.ReadResponse) {
	var state SiteRegionalSettingsModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}
	settings, err := fetchRegionalSettings(ctx, r.runner, state.WebURL.ValueString())
	if m365.IsNotFound(err) {
		resp.State.RemoveResource(ctx)
		return
	}
	if err != nil {
		resp.Diagnostics.AddError("Failed to read regional settings", err.Error())
		return
	}
	state.LocaleID = types.Int64Value(settings.LocaleId)
	state.TimeZoneID = types.Int64Value(settings.TimeZone.Id)
	resp.Diagnostics.Append(resp.State.Set(ctx, state)...)
}

// Update applies the changed settings.
func (r *SiteRegionalSettingsResource) Update(ctx context.Context, req resource.UpdateRequest, resp *resource.UpdateResponse) {
	var plan, state SiteRegionalSettingsModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}
	r.apply(ctx, &plan, state, resp.Diagnostics.AddError)
	if resp.Diagnostics.HasError() {
		return
	}
	plan.ID = state.ID
	resp.Diagnostics.Append(r.read(ctx, &plan)...)
	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// Delete leaves the site's settings as they are.
func (r *SiteRegionalSettingsResource) Delete(_ context.Context, _ resource.DeleteRequest, _ *resource.DeleteResponse) {
}

// ImportState imports by the web URL.
func (r *SiteRegionalSettingsResource) ImportState(ctx context.Context, req resource.ImportStateRequest, resp *resource.ImportStateResponse) {
	webURL, err := siteURLFromImportID(req.ID)
	if err != nil {
		resp.Diagnostics.AddError("Invalid import ID", err.Error())
		return
	}
	resp.Diagnostics.Append(resp.State.SetAttribute(ctx, path.Root("id"), webURL)...)
	resp.Diagnostics.Append(resp.State.SetAttribute(ctx, path.Root("web_url"), webURL)...)
}

// apply sets the locale and time zone that are configured and differ from
// prior, in one CSOM request.
func (r *SiteRegionalSettingsResource) apply(ctx context.Context, plan *SiteRegionalSettingsModel, prior SiteRegionalSettingsModel, addError func(string, string)) {
	var actions strings.Builder
	paths := csomWebPaths + `<Property Id="4" ParentId="2" Name="RegionalSettings" />`
	if knownInt(plan.LocaleID) && !plan.LocaleID.Equal(prior.LocaleID) {
		fmt.Fprintf(&actions, `<SetProperty Id="10" ObjectPathId="4" Name="LocaleId"><Parameter Type="UInt32">%d</Parameter></SetProperty>`, plan.LocaleID.ValueInt64())
	}
	if knownInt(plan.TimeZoneID) && !plan.TimeZoneID.Equal(prior.TimeZoneID) {
		actions.WriteString(`<SetProperty Id="11" ObjectPathId="4" Name="TimeZone"><Parameter ObjectPathId="7" /></SetProperty>`)
		paths += fmt.Sprintf(`<Property Id="6" ParentId="4" Name="TimeZones" /><Method Id="7" ParentId="6" Name="GetById"><Parameters><Parameter Type="Int32">%d</Parameter></Parameters></Method>`, plan.TimeZoneID.ValueInt64())
	}
	if actions.Len() == 0 {
		return
	}
	actions.WriteString(`<Method Name="Update" Id="12" ObjectPathId="4" />`)
	if _, err := csomProcessQuery(ctx, r.runner, plan.WebURL.ValueString(), actions.String(), paths); err != nil {
		addError("Failed to update regional settings", err.Error())
	}
}

// read records the site's settings into model. SharePoint rejects an unknown
// locale or time zone with an error, so what it reports is what was set.
func (r *SiteRegionalSettingsResource) read(ctx context.Context, model *SiteRegionalSettingsModel) (diags diag.Diagnostics) {
	settings, err := fetchRegionalSettings(ctx, r.runner, model.WebURL.ValueString())
	if err != nil {
		diags.AddError("Failed to read regional settings", err.Error())
		return diags
	}
	model.LocaleID = types.Int64Value(settings.LocaleId)
	model.TimeZoneID = types.Int64Value(settings.TimeZone.Id)
	return diags
}

type regionalSettingsResponse struct {
	LocaleId int64 `json:"LocaleId"`
	TimeZone struct {
		Id int64 `json:"Id"`
	} `json:"TimeZone"`
}

func fetchRegionalSettings(ctx context.Context, runner *m365.Runner, webURL string) (*regionalSettingsResponse, error) {
	out, err := runner.Request(ctx, "get",
		strings.TrimRight(webURL, "/")+"/_api/web/RegionalSettings?$select=LocaleId,TimeZone/Id&$expand=TimeZone", nil, nil)
	if err != nil {
		return nil, err
	}
	var settings regionalSettingsResponse
	if err := json.Unmarshal(out, &settings); err != nil {
		return nil, fmt.Errorf("parsing regional settings: %w\nJSON: %s", err, out)
	}
	return &settings, nil
}

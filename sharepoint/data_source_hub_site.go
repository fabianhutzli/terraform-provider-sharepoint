package sharepoint

import (
	"context"
	"encoding/json"
	"fmt"
	"strings"

	"github.com/fabianhutzli/terraform-provider-sharepoint/internal/m365"
	"github.com/hashicorp/terraform-plugin-framework/datasource"
	"github.com/hashicorp/terraform-plugin-framework/datasource/schema"
	"github.com/hashicorp/terraform-plugin-framework/types"
)

var _ datasource.DataSource = &HubSiteDataSource{}

// HubSiteDataSource reads a hub site by its URL.
type HubSiteDataSource struct {
	runner *m365.Runner
}

// NewHubSiteDataSource returns a new sharepoint_hub_site data source.
func NewHubSiteDataSource() datasource.DataSource {
	return &HubSiteDataSource{}
}

type HubSiteDataSourceModel struct {
	URL                  types.String `tfsdk:"url"`
	HubSiteID            types.String `tfsdk:"hub_site_id"`
	SiteID               types.String `tfsdk:"site_id"`
	Title                types.String `tfsdk:"title"`
	Description          types.String `tfsdk:"description"`
	LogoURL              types.String `tfsdk:"logo_url"`
	SiteDesignID         types.String `tfsdk:"site_design_id"`
	RequiresJoinApproval types.Bool   `tfsdk:"requires_join_approval"`
	ParentHubSiteID      types.String `tfsdk:"parent_hub_site_id"`
}

// Metadata sets the data source type name.
func (d *HubSiteDataSource) Metadata(_ context.Context, req datasource.MetadataRequest, resp *datasource.MetadataResponse) {
	resp.TypeName = req.ProviderTypeName + "_hub_site"
}

// Schema defines the data source's Terraform schema.
func (d *HubSiteDataSource) Schema(_ context.Context, _ datasource.SchemaRequest, resp *datasource.SchemaResponse) {
	computed := func(desc string) schema.StringAttribute {
		return schema.StringAttribute{Computed: true, Description: desc}
	}
	resp.Schema = schema.Schema{
		Description: "Reads a hub site that isn't managed in this configuration, by its URL (m365 spo hubsite get).",
		Attributes: map[string]schema.Attribute{
			"url": schema.StringAttribute{
				Required:    true,
				Description: "Full URL of the hub site, e.g. https://contoso.sharepoint.com/sites/hub.",
			},
			"hub_site_id":    computed("ID of the hub registration, which sites use to join the hub."),
			"site_id":        computed("Site collection GUID of the hub site."),
			"title":          computed("Title of the hub."),
			"description":    computed("Description of the hub."),
			"logo_url":       computed("URL of the logo shown in the hub navigation."),
			"site_design_id": computed("ID of the site design applied to sites when they join the hub, or null if none is set."),
			"requires_join_approval": schema.BoolAttribute{
				Computed:    true,
				Description: "Whether sites must be approved before they can join the hub.",
			},
			"parent_hub_site_id": computed("ID of the hub this hub is associated with, or null."),
		},
	}
}

// Configure receives the shared *m365.Runner from the provider.
func (d *HubSiteDataSource) Configure(_ context.Context, req datasource.ConfigureRequest, resp *datasource.ConfigureResponse) {
	d.runner = runnerFromProviderData(req.ProviderData, &resp.Diagnostics)
}

// Read runs "m365 spo hubsite get --url".
func (d *HubSiteDataSource) Read(ctx context.Context, req datasource.ReadRequest, resp *datasource.ReadResponse) {
	var model HubSiteDataSourceModel
	resp.Diagnostics.Append(req.Config.Get(ctx, &model)...)
	if resp.Diagnostics.HasError() {
		return
	}

	out, err := d.runner.Run(ctx, "spo", "hubsite", "get", "--url", strings.TrimRight(model.URL.ValueString(), "/"))
	if err != nil {
		resp.Diagnostics.AddError("Failed to read hub site", err.Error())
		return
	}
	var hub hubSiteDataResponse
	if err := json.Unmarshal(out, &hub); err != nil {
		resp.Diagnostics.AddError("Failed to parse hub site response", fmt.Sprintf("%s\nJSON: %s", err, out))
		return
	}

	model.HubSiteID = types.StringValue(m365.NormalizeGUID(hub.ID))
	model.SiteID = types.StringValue(m365.NormalizeGUID(hub.SiteId))
	model.Title = types.StringValue(hub.Title)
	model.Description = types.StringValue(hub.Description)
	model.LogoURL = types.StringValue(hub.LogoUrl)
	model.SiteDesignID = optionalGUID(hub.SiteDesignId)
	model.RequiresJoinApproval = types.BoolValue(hub.RequiresJoinApproval)
	model.ParentHubSiteID = optionalGUID(hub.ParentHubSiteId)
	resp.Diagnostics.Append(resp.State.Set(ctx, model)...)
}

// optionalGUID returns null for an empty or all-zero GUID.
func optionalGUID(id string) types.String {
	id = m365.NormalizeGUID(id)
	if id == "" || id == emptyGUID {
		return types.StringNull()
	}
	return types.StringValue(id)
}

// hubSiteDataResponse matches the JSON returned by `m365 spo hubsite get`.
type hubSiteDataResponse struct {
	ID                   string `json:"ID"`
	SiteId               string `json:"SiteId"`
	SiteUrl              string `json:"SiteUrl"`
	Title                string `json:"Title"`
	Description          string `json:"Description"`
	LogoUrl              string `json:"LogoUrl"`
	SiteDesignId         string `json:"SiteDesignId"`
	RequiresJoinApproval bool   `json:"RequiresJoinApproval"`
	ParentHubSiteId      string `json:"ParentHubSiteId"`
}

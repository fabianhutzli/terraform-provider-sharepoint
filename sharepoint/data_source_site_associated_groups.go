package sharepoint

import (
	"context"
	"encoding/json"
	"fmt"

	"github.com/fabianhutzli/terraform-provider-sharepoint/internal/m365"
	"github.com/hashicorp/terraform-plugin-framework/datasource"
	"github.com/hashicorp/terraform-plugin-framework/datasource/schema"
	"github.com/hashicorp/terraform-plugin-framework/types"
)

var _ datasource.DataSource = &SiteAssociatedGroupsDataSource{}

// SiteAssociatedGroupsDataSource reads a site's associated Owners, Members
// and Visitors groups.
type SiteAssociatedGroupsDataSource struct {
	runner *m365.Runner
}

// NewSiteAssociatedGroupsDataSource returns a new
// sharepoint_site_associated_groups data source.
func NewSiteAssociatedGroupsDataSource() datasource.DataSource {
	return &SiteAssociatedGroupsDataSource{}
}

type SiteAssociatedGroupsModel struct {
	SiteURL           types.String `tfsdk:"site_url"`
	OwnersGroupID     types.Int64  `tfsdk:"owners_group_id"`
	OwnersGroupName   types.String `tfsdk:"owners_group_name"`
	MembersGroupID    types.Int64  `tfsdk:"members_group_id"`
	MembersGroupName  types.String `tfsdk:"members_group_name"`
	VisitorsGroupID   types.Int64  `tfsdk:"visitors_group_id"`
	VisitorsGroupName types.String `tfsdk:"visitors_group_name"`
}

// Metadata sets the data source type name.
func (d *SiteAssociatedGroupsDataSource) Metadata(_ context.Context, req datasource.MetadataRequest, resp *datasource.MetadataResponse) {
	resp.TypeName = req.ProviderTypeName + "_site_associated_groups"
}

// Schema defines the data source's Terraform schema.
func (d *SiteAssociatedGroupsDataSource) Schema(_ context.Context, _ datasource.SchemaRequest, resp *datasource.SchemaResponse) {
	groupID := func(role string) schema.Int64Attribute {
		return schema.Int64Attribute{Computed: true, Description: fmt.Sprintf("Numeric ID of the site's associated %s group, or null if the site has none.", role)}
	}
	groupName := func(role string) schema.StringAttribute {
		return schema.StringAttribute{Computed: true, Description: fmt.Sprintf("Name of the site's associated %s group, or null if the site has none.", role)}
	}
	resp.Schema = schema.Schema{
		Description: "Reads a site's associated Owners, Members and Visitors groups (m365 spo group get --associatedGroup). " +
			"Use their IDs instead of names such as \"HR Members\", which depend on the site title and language.",
		Attributes: map[string]schema.Attribute{
			"site_url": schema.StringAttribute{
				Required:    true,
				Description: "Full URL of the site, e.g. https://contoso.sharepoint.com/sites/hr.",
			},
			"owners_group_id":     groupID("Owners"),
			"owners_group_name":   groupName("Owners"),
			"members_group_id":    groupID("Members"),
			"members_group_name":  groupName("Members"),
			"visitors_group_id":   groupID("Visitors"),
			"visitors_group_name": groupName("Visitors"),
		},
	}
}

// Configure receives the shared *m365.Runner from the provider.
func (d *SiteAssociatedGroupsDataSource) Configure(_ context.Context, req datasource.ConfigureRequest, resp *datasource.ConfigureResponse) {
	d.runner = runnerFromProviderData(req.ProviderData, &resp.Diagnostics)
}

// Read runs "m365 spo group get --associatedGroup" for each of the three groups.
func (d *SiteAssociatedGroupsDataSource) Read(ctx context.Context, req datasource.ReadRequest, resp *datasource.ReadResponse) {
	var model SiteAssociatedGroupsModel
	resp.Diagnostics.Append(req.Config.Get(ctx, &model)...)
	if resp.Diagnostics.HasError() {
		return
	}
	siteURL := model.SiteURL.ValueString()

	for _, g := range []struct {
		role string
		id   *types.Int64
		name *types.String
	}{
		{"Owner", &model.OwnersGroupID, &model.OwnersGroupName},
		{"Member", &model.MembersGroupID, &model.MembersGroupName},
		{"Visitor", &model.VisitorsGroupID, &model.VisitorsGroupName},
	} {
		out, err := d.runner.Run(ctx, "spo", "group", "get", "--webUrl", siteURL, "--associatedGroup", g.role)
		if m365.IsNotFound(err) {
			*g.id, *g.name = types.Int64Null(), types.StringNull()
			continue
		}
		if err != nil {
			resp.Diagnostics.AddError(fmt.Sprintf("Failed to read the site's associated %s group", g.role), err.Error())
			return
		}
		var group siteGroupResponse
		if err := json.Unmarshal(out, &group); err != nil {
			resp.Diagnostics.AddError("Failed to parse site group response", fmt.Sprintf("%s\nJSON: %s", err, out))
			return
		}
		// A site without the group answers with an empty object rather than an error.
		if group.Id == 0 {
			*g.id, *g.name = types.Int64Null(), types.StringNull()
			continue
		}
		*g.id, *g.name = types.Int64Value(int64(group.Id)), types.StringValue(group.Title)
	}

	resp.Diagnostics.Append(resp.State.Set(ctx, model)...)
}

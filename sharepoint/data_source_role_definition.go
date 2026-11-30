package sharepoint

import (
	"context"
	"encoding/json"
	"fmt"
	"sort"

	"github.com/fabianhutzli/terraform-provider-sharepoint/internal/m365"
	"github.com/hashicorp/terraform-plugin-framework-validators/datasourcevalidator"
	"github.com/hashicorp/terraform-plugin-framework-validators/stringvalidator"
	"github.com/hashicorp/terraform-plugin-framework/datasource"
	"github.com/hashicorp/terraform-plugin-framework/datasource/schema"
	"github.com/hashicorp/terraform-plugin-framework/path"
	"github.com/hashicorp/terraform-plugin-framework/schema/validator"
	"github.com/hashicorp/terraform-plugin-framework/types"
)

var _ datasource.DataSource = &RoleDefinitionDataSource{}
var _ datasource.DataSourceWithConfigValidators = &RoleDefinitionDataSource{}

// RoleDefinitionDataSource looks up a permission level (role definition) on a
// site by name or by built-in role type.
type RoleDefinitionDataSource struct {
	runner *m365.Runner
}

// NewRoleDefinitionDataSource returns a new sharepoint_role_definition data source.
func NewRoleDefinitionDataSource() datasource.DataSource {
	return &RoleDefinitionDataSource{}
}

// roleTypeKinds maps SharePoint's RoleTypeKind values to their names. Custom
// permission levels have RoleTypeKind 0 (None).
var roleTypeKinds = map[int]string{
	0: "None",
	1: "Guest",
	2: "Reader",
	3: "Contributor",
	4: "WebDesigner",
	5: "Administrator",
	6: "Editor",
	7: "Reviewer",
	8: "RestrictedReader",
	9: "System",
}

type RoleDefinitionDataSourceModel struct {
	SiteURL         types.String `tfsdk:"site_url"`
	Name            types.String `tfsdk:"name"`
	RoleType        types.String `tfsdk:"role_type"`
	ID              types.Int64  `tfsdk:"id"`
	Description     types.String `tfsdk:"description"`
	BasePermissions types.Set    `tfsdk:"base_permissions"`
	Hidden          types.Bool   `tfsdk:"hidden"`
}

// Metadata sets the data source type name.
func (d *RoleDefinitionDataSource) Metadata(_ context.Context, req datasource.MetadataRequest, resp *datasource.MetadataResponse) {
	resp.TypeName = req.ProviderTypeName + "_role_definition"
}

// Schema defines the data source's Terraform schema.
func (d *RoleDefinitionDataSource) Schema(_ context.Context, _ datasource.SchemaRequest, resp *datasource.SchemaResponse) {
	var builtIn []string
	for kind, name := range roleTypeKinds {
		if kind != 0 {
			builtIn = append(builtIn, name)
		}
	}
	sort.Strings(builtIn)
	resp.Schema = schema.Schema{
		Description: "Looks up a permission level (role definition) on a site (m365 spo roledefinition list), by name or by built-in role type. " +
			"Look built-in levels up by role_type: their names follow the site's language, so \"Read\" is \"Lesen\" on a German site.",
		Attributes: map[string]schema.Attribute{
			"site_url": schema.StringAttribute{
				Required:    true,
				Description: "Full URL of the site, e.g. https://contoso.sharepoint.com/sites/hr.",
			},
			"name": schema.StringAttribute{
				Optional:    true,
				Computed:    true,
				Description: "Name of the permission level. Specify name or role_type.",
			},
			"role_type": schema.StringAttribute{
				Optional:    true,
				Computed:    true,
				Description: "Built-in role type: " + joinQuoted(builtIn) + ". Specify name or role_type. \"None\" for a custom level.",
				Validators:  []validator.String{stringvalidator.OneOf(builtIn...)},
			},
			"id": schema.Int64Attribute{
				Computed:    true,
				Description: "Numeric ID of the permission level.",
			},
			"description": schema.StringAttribute{
				Computed:    true,
				Description: "Description of the permission level.",
			},
			"base_permissions": schema.SetAttribute{
				Computed:    true,
				ElementType: types.StringType,
				Description: "Permissions the level grants.",
			},
			"hidden": schema.BoolAttribute{
				Computed:    true,
				Description: "Whether SharePoint hides the level, as with Limited Access.",
			},
		},
	}
}

// ConfigValidators requires exactly one of name and role_type.
func (d *RoleDefinitionDataSource) ConfigValidators(_ context.Context) []datasource.ConfigValidator {
	return []datasource.ConfigValidator{
		datasourcevalidator.ExactlyOneOf(path.MatchRoot("name"), path.MatchRoot("role_type")),
	}
}

// Configure receives the shared *m365.Runner from the provider.
func (d *RoleDefinitionDataSource) Configure(_ context.Context, req datasource.ConfigureRequest, resp *datasource.ConfigureResponse) {
	d.runner = runnerFromProviderData(req.ProviderData, &resp.Diagnostics)
}

// Read lists the site's role definitions and picks the matching one.
func (d *RoleDefinitionDataSource) Read(ctx context.Context, req datasource.ReadRequest, resp *datasource.ReadResponse) {
	var model RoleDefinitionDataSourceModel
	resp.Diagnostics.Append(req.Config.Get(ctx, &model)...)
	if resp.Diagnostics.HasError() {
		return
	}

	out, err := d.runner.Run(ctx, "spo", "roledefinition", "list", "--webUrl", model.SiteURL.ValueString())
	if err != nil {
		resp.Diagnostics.AddError("Failed to list permission levels", err.Error())
		return
	}
	var defs []roleDefinitionWithHidden
	if err := json.Unmarshal(out, &defs); err != nil {
		resp.Diagnostics.AddError("Failed to parse role definition list", fmt.Sprintf("%s\nJSON: %s", err, out))
		return
	}

	def, err := pickRoleDefinition(defs, model.Name.ValueString(), model.RoleType.ValueString())
	if err != nil {
		resp.Diagnostics.AddError("Permission level not found", err.Error())
		return
	}

	model.ID = types.Int64Value(int64(def.Id))
	model.Name = types.StringValue(def.Name)
	model.RoleType = types.StringValue(roleTypeName(def.RoleTypeKind))
	model.Description = types.StringValue(def.Description)
	model.Hidden = types.BoolValue(def.Hidden)
	perms := def.BasePermissionsValue
	if perms == nil {
		perms = []string{}
	}
	set, diags := types.SetValueFrom(ctx, types.StringType, perms)
	resp.Diagnostics.Append(diags...)
	model.BasePermissions = set
	resp.Diagnostics.Append(resp.State.Set(ctx, model)...)
}

// roleDefinitionWithHidden is a role definition from `m365 spo roledefinition
// list`, with its Hidden flag.
type roleDefinitionWithHidden struct {
	roleDefinitionResponse
	Hidden bool `json:"Hidden"`
}

// pickRoleDefinition returns the role definition with the given name, or of
// the given built-in role type.
func pickRoleDefinition(defs []roleDefinitionWithHidden, name, roleType string) (*roleDefinitionWithHidden, error) {
	for i := range defs {
		if name != "" && defs[i].Name == name {
			return &defs[i], nil
		}
		if roleType != "" && defs[i].RoleTypeKind != 0 && roleTypeName(defs[i].RoleTypeKind) == roleType {
			return &defs[i], nil
		}
	}
	if name != "" {
		return nil, fmt.Errorf("the site has no permission level named %q", name)
	}
	return nil, fmt.Errorf("the site has no built-in permission level of type %q", roleType)
}

// roleTypeName returns the name of a RoleTypeKind, or its number if unknown.
func roleTypeName(kind int) string {
	if name, ok := roleTypeKinds[kind]; ok {
		return name
	}
	return fmt.Sprintf("%d", kind)
}

// joinQuoted formats names as "a", "b" and "c".
func joinQuoted(names []string) string {
	s := ""
	for i, n := range names {
		switch {
		case i == 0:
		case i == len(names)-1:
			s += " or "
		default:
			s += ", "
		}
		s += fmt.Sprintf("%q", n)
	}
	return s
}

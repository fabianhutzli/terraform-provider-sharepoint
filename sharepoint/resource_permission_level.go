package sharepoint

import (
	"context"
	"encoding/json"
	"fmt"
	"strings"

	"github.com/fabianhutzli/terraform-provider-sharepoint/internal/m365"
	"github.com/hashicorp/terraform-plugin-framework-validators/setvalidator"
	"github.com/hashicorp/terraform-plugin-framework-validators/stringvalidator"
	"github.com/hashicorp/terraform-plugin-framework/resource"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/int64planmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/planmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/stringplanmodifier"
	"github.com/hashicorp/terraform-plugin-framework/schema/validator"
	"github.com/hashicorp/terraform-plugin-framework/types"
)

var _ resource.Resource = &PermissionLevelResource{}
var _ resource.ResourceWithImportState = &PermissionLevelResource{}

// PermissionLevelResource manages a custom permission level (role
// definition) on a SharePoint Online site.
type PermissionLevelResource struct {
	runner *m365.Runner
}

// NewPermissionLevelResource returns a new sharepoint_permission_level resource.
func NewPermissionLevelResource() resource.Resource {
	return &PermissionLevelResource{}
}

type PermissionLevelModel struct {
	ID               types.String `tfsdk:"id"`
	SiteURL          types.String `tfsdk:"site_url"`
	Name             types.String `tfsdk:"name"`
	Description      types.String `tfsdk:"description"`
	BasePermissions  types.Set    `tfsdk:"base_permissions"`
	RoleDefinitionID types.Int64  `tfsdk:"role_definition_id"`
}

// Metadata sets the resource type name.
func (r *PermissionLevelResource) Metadata(_ context.Context, req resource.MetadataRequest, resp *resource.MetadataResponse) {
	resp.TypeName = req.ProviderTypeName + "_permission_level"
}

// Schema defines the resource's Terraform schema.
func (r *PermissionLevelResource) Schema(_ context.Context, _ resource.SchemaRequest, resp *resource.SchemaResponse) {
	resp.Schema = schema.Schema{
		Description: "Creates a custom permission level (role definition) on a SharePoint Online site using the M365 CLI (m365 spo roledefinition add). The name, description and permissions are updated in place, so groups and users keep their assignments; changing site_url replaces it.",
		Attributes: map[string]schema.Attribute{
			"id": schema.StringAttribute{
				Computed:      true,
				Description:   "Composite resource ID: <site_url>|<role_definition_id>.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.UseStateForUnknown()},
			},
			"site_url": schema.StringAttribute{
				Required:      true,
				Description:   "Full URL of the SharePoint site, e.g. https://contoso.sharepoint.com/sites/hub.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.RequiresReplace()},
			},
			"name": schema.StringAttribute{
				Required:    true,
				Description: "Display name of the permission level. Changing this renames it in place.",
			},
			"description": schema.StringAttribute{
				Optional:      true,
				Computed:      true,
				Description:   "Description of the permission level.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.UseStateForUnknown()},
			},
			"base_permissions": schema.SetAttribute{
				Required:    true,
				ElementType: types.StringType,
				Description: `Set of SharePoint permission flag names to include. Order is not significant. Changing this updates the permission level in place. Common values: ViewListItems, AddListItems, EditListItems, DeleteListItems, OpenItems, ViewVersions, DeleteVersions, ManagePersonalViews, ManageLists, ViewFormPages, Open, ViewPages, CreateAlerts, UseClientIntegration, UseRemoteAPIs, BrowseUserInfo, EditMyUserInfo.`,
				Validators:  []validator.Set{setvalidator.ValueStringsAre(stringvalidator.OneOf(permissionKindNames()...))},
			},
			"role_definition_id": schema.Int64Attribute{
				Computed:      true,
				Description:   "Numeric ID assigned by SharePoint to this role definition.",
				PlanModifiers: []planmodifier.Int64{int64planmodifier.UseStateForUnknown()},
			},
		},
	}
}

// Configure receives the shared *m365.Runner from the provider.
func (r *PermissionLevelResource) Configure(_ context.Context, req resource.ConfigureRequest, resp *resource.ConfigureResponse) {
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

// Create runs "m365 spo roledefinition add" to create the permission level
// (or adopts an existing role definition with the same name, if found).
func (r *PermissionLevelResource) Create(ctx context.Context, req resource.CreateRequest, resp *resource.CreateResponse) {
	var plan PermissionLevelModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	if resp.Diagnostics.HasError() {
		return
	}

	var perms []string
	resp.Diagnostics.Append(plan.BasePermissions.ElementsAs(ctx, &perms, false)...)
	// perms is the set of permission names from config; order is irrelevant for the API.
	if resp.Diagnostics.HasError() {
		return
	}

	// Adopt an existing role definition with the same name if one is already present
	// (e.g. left over from a prior apply that failed after the CLI call succeeded
	// server-side but before Terraform could save state).
	roleDef, lookupErr := findRoleDefinitionByName(ctx, r.runner, plan.SiteURL.ValueString(), plan.Name.ValueString())
	if lookupErr != nil {
		args := []string{
			"spo", "roledefinition", "add",
			"--webUrl", plan.SiteURL.ValueString(),
			"--name", plan.Name.ValueString(),
			"--rights", strings.Join(perms, ","),
		}
		if !plan.Description.IsNull() && !plan.Description.IsUnknown() && plan.Description.ValueString() != "" {
			args = append(args, "--description", plan.Description.ValueString())
		}

		// spo roledefinition add produces no stdout on success (only stderr progress
		// messages), so the new role definition's ID must be looked up afterwards.
		if err := r.runner.Exec(ctx, args...); err != nil {
			resp.Diagnostics.AddError("Failed to create permission level", err.Error())
			return
		}

		roleDef, lookupErr = findRoleDefinitionByName(ctx, r.runner, plan.SiteURL.ValueString(), plan.Name.ValueString())
		if lookupErr != nil {
			resp.Diagnostics.AddError("Failed to locate created permission level", lookupErr.Error())
			return
		}
	}

	plan.RoleDefinitionID = types.Int64Value(int64(roleDef.Id))
	plan.ID = types.StringValue(fmt.Sprintf("%s|%d", plan.SiteURL.ValueString(), roleDef.Id))
	if plan.Description.IsNull() || plan.Description.IsUnknown() {
		plan.Description = types.StringValue(roleDef.Description)
	}

	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// ---- Read ----

// Read runs "m365 spo roledefinition get" to refresh state.
func (r *PermissionLevelResource) Read(ctx context.Context, req resource.ReadRequest, resp *resource.ReadResponse) {
	var state PermissionLevelModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}

	roleJSON, err := r.runner.Run(ctx, "spo", "roledefinition", "get",
		"--webUrl", state.SiteURL.ValueString(),
		"--id", fmt.Sprintf("%d", state.RoleDefinitionID.ValueInt64()),
	)
	if m365.IsNotFound(err) {
		resp.State.RemoveResource(ctx)
		return
	}
	if err != nil {
		resp.Diagnostics.AddError("Failed to read permission level", err.Error())
		return
	}

	var roleDef roleDefinitionResponse
	if err := json.Unmarshal(roleJSON, &roleDef); err != nil {
		resp.Diagnostics.AddError("Failed to parse role definition response",
			fmt.Sprintf("%s\nJSON: %s", err.Error(), string(roleJSON)))
		return
	}

	state.Name = types.StringValue(roleDef.Name)
	state.Description = types.StringValue(roleDef.Description)
	// BasePermissionsValue is the parsed permission-name list added by the CLI's
	// setFriendlyPermissions() call on roledefinition list/get output.
	if len(roleDef.BasePermissionsValue) > 0 {
		permsSet, diags := types.SetValueFrom(ctx, types.StringType, roleDef.BasePermissionsValue)
		resp.Diagnostics.Append(diags...)
		if !resp.Diagnostics.HasError() {
			state.BasePermissions = permsSet
		}
	}

	resp.Diagnostics.Append(resp.State.Set(ctx, state)...)
}

// ---- Update ----

// Update changes the permission level in place with a MERGE request on the
// role definition, because the CLI has no command for it. Replacing it
// instead would remove it from every group and user that holds it.
func (r *PermissionLevelResource) Update(ctx context.Context, req resource.UpdateRequest, resp *resource.UpdateResponse) {
	var plan, state PermissionLevelModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}

	var perms []string
	resp.Diagnostics.Append(plan.BasePermissions.ElementsAs(ctx, &perms, false)...)
	if resp.Diagnostics.HasError() {
		return
	}
	high, low, err := basePermissionsMask(perms)
	if err != nil {
		resp.Diagnostics.AddError("Invalid base_permissions", err.Error())
		return
	}

	update := map[string]any{
		"Name":            plan.Name.ValueString(),
		"BasePermissions": map[string]string{"High": high, "Low": low},
	}
	if !plan.Description.IsUnknown() && !plan.Description.IsNull() {
		update["Description"] = plan.Description.ValueString()
	}
	body, err := json.Marshal(update)
	if err != nil {
		resp.Diagnostics.AddError("Failed to build the permission level update", err.Error())
		return
	}
	url := fmt.Sprintf("%s/_api/web/roledefinitions(%d)", strings.TrimRight(state.SiteURL.ValueString(), "/"), state.RoleDefinitionID.ValueInt64())
	if _, err := r.runner.Request(ctx, "post", url, body, map[string]string{
		"x-http-method": "MERGE",
		"if-match":      "*",
	}); err != nil {
		resp.Diagnostics.AddError("Failed to update permission level", err.Error())
		return
	}

	plan.ID = state.ID
	plan.RoleDefinitionID = state.RoleDefinitionID
	if plan.Description.IsUnknown() || plan.Description.IsNull() {
		plan.Description = state.Description
	}
	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// ---- Delete ----

// Delete runs "m365 spo roledefinition remove" to remove the permission level.
func (r *PermissionLevelResource) Delete(ctx context.Context, req resource.DeleteRequest, resp *resource.DeleteResponse) {
	var state PermissionLevelModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}

	err := r.runner.Exec(ctx, "spo", "roledefinition", "remove",
		"--webUrl", state.SiteURL.ValueString(),
		"--id", fmt.Sprintf("%d", state.RoleDefinitionID.ValueInt64()),
		"--force",
	)
	if err != nil && !alreadyRemoved(ctx, r.runner, err, "spo", "roledefinition", "get",
		"--webUrl", state.SiteURL.ValueString(), "--id", fmt.Sprintf("%d", state.RoleDefinitionID.ValueInt64())) {
		resp.Diagnostics.AddError("Failed to remove permission level", err.Error())
	}
}

// ---- Import ----

// ImportState imports an existing custom permission level by
// "<site_url>|<role_definition_id>". Built-in levels are refused: this
// resource would try to delete them on destroy or replacement.
func (r *PermissionLevelResource) ImportState(ctx context.Context, req resource.ImportStateRequest, resp *resource.ImportStateResponse) {
	siteURL, roleID, err := splitNumericImportID(req.ID, "role_definition_id")
	if err != nil {
		resp.Diagnostics.AddError("Invalid import ID", err.Error())
		return
	}
	if r.runner == nil {
		resp.Diagnostics.AddError("Provider not configured", "The provider must be configured before resources can be imported.")
		return
	}

	roleJSON, err := r.runner.Run(ctx, "spo", "roledefinition", "get",
		"--webUrl", siteURL,
		"--id", fmt.Sprintf("%d", roleID),
	)
	if err != nil {
		resp.Diagnostics.AddError("Failed to read permission level", err.Error())
		return
	}

	var roleDef roleDefinitionResponse
	if err := json.Unmarshal(roleJSON, &roleDef); err != nil {
		resp.Diagnostics.AddError("Failed to parse role definition response",
			fmt.Sprintf("%s\nJSON: %s", err.Error(), string(roleJSON)))
		return
	}
	if !roleDef.isCustom() {
		resp.Diagnostics.AddError("Cannot import permission level",
			fmt.Sprintf("%q is a built-in permission level; only custom permission levels can be managed by this resource.", roleDef.Name))
		return
	}

	permsSet, diags := types.SetValueFrom(ctx, types.StringType, roleDef.BasePermissionsValue)
	resp.Diagnostics.Append(diags...)
	if resp.Diagnostics.HasError() {
		return
	}

	resp.Diagnostics.Append(resp.State.Set(ctx, PermissionLevelModel{
		ID:               types.StringValue(fmt.Sprintf("%s|%d", siteURL, roleID)),
		SiteURL:          types.StringValue(siteURL),
		Name:             types.StringValue(roleDef.Name),
		Description:      types.StringValue(roleDef.Description),
		BasePermissions:  permsSet,
		RoleDefinitionID: types.Int64Value(roleID),
	})...)
}

// roleDefinitionResponse matches the JSON returned by m365 spo roledefinition get/list.
// BasePermissionsValue is added by the CLI's setFriendlyPermissions() call and contains
// the parsed list of permission flag names derived from the BasePermissions bitmask.
type roleDefinitionResponse struct {
	Id                   int      `json:"Id"`
	Name                 string   `json:"Name"`
	Description          string   `json:"Description"`
	BasePermissionsValue []string `json:"BasePermissionsValue"`
	RoleTypeKind         int      `json:"RoleTypeKind"`
}

// isCustom reports whether this is a user-created permission level.
// SharePoint's built-in levels all have a non-zero RoleTypeKind.
func (r *roleDefinitionResponse) isCustom() bool {
	return r.RoleTypeKind == 0
}

// findRoleDefinitionByName lists all role definitions on the site and returns the one
// matching name. roledefinition add returns no output and roledefinition get requires
// an ID, so this is the only way to resolve the ID of a just-created role definition.
func findRoleDefinitionByName(ctx context.Context, runner *m365.Runner, siteURL, name string) (*roleDefinitionResponse, error) {
	listJSON, err := runner.Run(ctx, "spo", "roledefinition", "list", "--webUrl", siteURL)
	if err != nil {
		return nil, err
	}

	var roleDefs []roleDefinitionResponse
	if err := json.Unmarshal(listJSON, &roleDefs); err != nil {
		return nil, fmt.Errorf("parsing role definition list: %w\nJSON: %s", err, string(listJSON))
	}

	for i := range roleDefs {
		if roleDefs[i].Name == name {
			return &roleDefs[i], nil
		}
	}
	return nil, fmt.Errorf("role definition %q not found on site %q after creation", name, siteURL)
}

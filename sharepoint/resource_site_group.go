package sharepoint

import (
	"context"
	"encoding/json"
	"fmt"
	"strings"

	"github.com/fabianhutzli/terraform-provider-sharepoint/internal/m365"
	"github.com/hashicorp/terraform-plugin-framework/resource"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/int64planmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/planmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/stringplanmodifier"
	"github.com/hashicorp/terraform-plugin-framework/types"
)

var _ resource.Resource = &SiteGroupResource{}
var _ resource.ResourceWithImportState = &SiteGroupResource{}

// SiteGroupResource manages a SharePoint Online site group and its assigned
// permission level.
type SiteGroupResource struct {
	runner *m365.Runner
}

// NewSiteGroupResource returns a new sharepoint_site_group resource.
func NewSiteGroupResource() resource.Resource {
	return &SiteGroupResource{}
}

type SiteGroupModel struct {
	ID              types.String `tfsdk:"id"`
	SiteURL         types.String `tfsdk:"site_url"`
	Name            types.String `tfsdk:"name"`
	Description     types.String `tfsdk:"description"`
	PermissionLevel types.String `tfsdk:"permission_level"`
	OwnerGroupID    types.Int64  `tfsdk:"owner_group_id"`
	GroupID         types.Int64  `tfsdk:"group_id"`
}

// Metadata sets the resource type name.
func (r *SiteGroupResource) Metadata(_ context.Context, req resource.MetadataRequest, resp *resource.MetadataResponse) {
	resp.TypeName = req.ProviderTypeName + "_site_group"
}

// Schema defines the resource's Terraform schema.
func (r *SiteGroupResource) Schema(_ context.Context, _ resource.SchemaRequest, resp *resource.SchemaResponse) {
	resp.Schema = schema.Schema{
		Description: "Creates a SharePoint Online site group and assigns a permission level using the M365 CLI (m365 spo group add). The name, description and permission level can be updated in place; changing site_url replaces the group.",
		Attributes: map[string]schema.Attribute{
			"id": schema.StringAttribute{
				Computed:      true,
				Description:   "Composite resource ID: <site_url>|<group_id>.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.UseStateForUnknown()},
			},
			"site_url": schema.StringAttribute{
				Required:      true,
				Description:   "Full URL of the SharePoint site, e.g. https://contoso.sharepoint.com/sites/hub.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.RequiresReplace()},
			},
			"name": schema.StringAttribute{
				Required:    true,
				Description: "Display name of the SharePoint site group. Changing this renames the group in place.",
			},
			"description": schema.StringAttribute{
				Optional:    true,
				Computed:    true,
				Description: "Description of the site group. Can be updated in-place.",
			},
			"permission_level": schema.StringAttribute{
				Optional: true,
				Computed: true,
				Description: "Name of the permission level (role definition) the group holds on the site, e.g. Contribute, Read, or a custom level name. " +
					"Read from the site on every refresh, so a level changed outside Terraform shows up in the plan. Changing it replaces the group's " +
					"role assignment on the site in place; the group itself is kept. Leave it unset to not manage the group's permissions.",
				// Unset in config, keep the refreshed value instead of planning it
				// as unknown on every other change.
				PlanModifiers: []planmodifier.String{stringplanmodifier.UseStateForUnknown()},
			},
			"owner_group_id": schema.Int64Attribute{
				Optional: true,
				Computed: true,
				Description: "Numeric ID of the site group that owns this group and so can manage its members, e.g. the site's Owners group " +
					"from the sharepoint_site_associated_groups data source. Null when a user owns the group. Unset, the current owner is only recorded.",
				PlanModifiers: []planmodifier.Int64{int64planmodifier.UseStateForUnknown()},
			},
			"group_id": schema.Int64Attribute{
				Computed:      true,
				Description:   "Numeric SharePoint ID of the site group.",
				PlanModifiers: []planmodifier.Int64{int64planmodifier.UseStateForUnknown()},
			},
		},
	}
}

// Configure receives the shared *m365.Runner from the provider.
func (r *SiteGroupResource) Configure(_ context.Context, req resource.ConfigureRequest, resp *resource.ConfigureResponse) {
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

// Create runs "m365 spo group add" to create the site group, then "m365 spo
// web roleassignment add" to assign its permission level.
func (r *SiteGroupResource) Create(ctx context.Context, req resource.CreateRequest, resp *resource.CreateResponse) {
	var plan SiteGroupModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	if resp.Diagnostics.HasError() {
		return
	}

	args := []string{
		"spo", "group", "add",
		"--webUrl", plan.SiteURL.ValueString(),
		"--name", plan.Name.ValueString(),
	}
	if !plan.Description.IsNull() && !plan.Description.IsUnknown() {
		args = append(args, "--description", plan.Description.ValueString())
	}
	// v11: group add no longer accepts --roleDefinitionName; permission assignment is
	// done as a separate web roleassignment call after the group is created.

	groupJSON, err := r.runner.Run(ctx, args...)
	if err != nil {
		resp.Diagnostics.AddError("Failed to create site group", err.Error())
		return
	}

	var group siteGroupResponse
	if err := json.Unmarshal(groupJSON, &group); err != nil {
		resp.Diagnostics.AddError("Failed to parse site group response",
			fmt.Sprintf("%s\nJSON: %s", err.Error(), string(groupJSON)))
		return
	}

	plan.GroupID = types.Int64Value(int64(group.Id))
	plan.ID = types.StringValue(fmt.Sprintf("%s|%d", plan.SiteURL.ValueString(), group.Id))
	plan.Name = types.StringValue(group.Title)
	plan.Description = types.StringValue(group.Description)
	if plan.PermissionLevel.IsNull() || plan.PermissionLevel.IsUnknown() {
		plan.PermissionLevel = types.StringValue("")
	}

	if permLevel := plan.PermissionLevel.ValueString(); permLevel != "" {
		if err := r.runner.Exec(ctx, "spo", "web", "roleassignment", "add",
			"--webUrl", plan.SiteURL.ValueString(),
			"--groupName", plan.Name.ValueString(),
			"--roleDefinitionName", permLevel,
		); err != nil {
			resp.Diagnostics.AddError("Failed to assign permission level to site group", err.Error())
			return
		}
	}

	if knownInt(plan.OwnerGroupID) {
		if err := setSiteGroupOwner(ctx, r.runner, plan.SiteURL.ValueString(), plan.GroupID.ValueInt64(), plan.OwnerGroupID.ValueInt64()); err != nil {
			resp.Diagnostics.AddError("Failed to set the site group's owner", err.Error())
			return
		}
	}
	owner, err := siteGroupOwnerGroupID(ctx, r.runner, plan.SiteURL.ValueString(), plan.GroupID.ValueInt64())
	if err != nil {
		resp.Diagnostics.AddError("Failed to read the site group's owner", err.Error())
		return
	}
	plan.OwnerGroupID = owner

	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// ---- Read ----

// Read runs "m365 spo group get" to refresh state.
func (r *SiteGroupResource) Read(ctx context.Context, req resource.ReadRequest, resp *resource.ReadResponse) {
	var state SiteGroupModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}

	groupJSON, err := r.runner.Run(ctx, "spo", "group", "get",
		"--webUrl", state.SiteURL.ValueString(),
		"--id", fmt.Sprintf("%d", state.GroupID.ValueInt64()),
	)
	if m365.IsNotFound(err) {
		resp.State.RemoveResource(ctx)
		return
	}
	if err != nil {
		resp.Diagnostics.AddError("Failed to read site group", err.Error())
		return
	}

	var group siteGroupResponse
	if err := json.Unmarshal(groupJSON, &group); err != nil {
		resp.Diagnostics.AddError("Failed to parse site group response",
			fmt.Sprintf("%s\nJSON: %s", err.Error(), string(groupJSON)))
		return
	}

	state.Name = types.StringValue(group.Title)
	state.Description = types.StringValue(group.Description)

	// spo group get doesn't return the group's permission level; it comes from
	// the site's role assignments.
	level, err := r.permissionLevel(ctx, state.SiteURL.ValueString(), state.GroupID.ValueInt64())
	if err != nil {
		// A group with several levels can't be represented. Keep the recorded
		// value rather than fail every refresh of the configuration.
		resp.Diagnostics.AddWarning("Could not refresh the site group's permission level", err.Error())
	} else {
		state.PermissionLevel = types.StringValue(level)
	}

	owner, err := siteGroupOwnerGroupID(ctx, r.runner, state.SiteURL.ValueString(), state.GroupID.ValueInt64())
	if err != nil {
		resp.Diagnostics.AddError("Failed to read the site group's owner", err.Error())
		return
	}
	state.OwnerGroupID = owner

	resp.Diagnostics.Append(resp.State.Set(ctx, state)...)
}

// permissionLevel returns the permission level the group holds on the site,
// or "" if it holds none.
func (r *SiteGroupResource) permissionLevel(ctx context.Context, siteURL string, groupID int64) (string, error) {
	webJSON, err := r.runner.Run(ctx, "spo", "web", "get", "--url", siteURL, "--withPermissions")
	if err != nil {
		return "", fmt.Errorf("reading site permissions: %w", err)
	}
	var web webRoleAssignmentsResponse
	if err := json.Unmarshal(webJSON, &web); err != nil {
		return "", fmt.Errorf("parsing site permissions response: %w", err)
	}
	return web.groupPermissionLevel(groupID)
}

// ---- Update ----

// Update runs "m365 spo group set" to rename the group or change its
// description, and replaces its role assignment on the site when
// permission_level changes.
func (r *SiteGroupResource) Update(ctx context.Context, req resource.UpdateRequest, resp *resource.UpdateResponse) {
	var plan, state SiteGroupModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}

	siteURL := state.SiteURL.ValueString()
	groupID := fmt.Sprintf("%d", state.GroupID.ValueInt64())

	var changes []string
	if !plan.Name.Equal(state.Name) {
		changes = append(changes, "--newName", plan.Name.ValueString())
	}
	if !plan.Description.IsUnknown() && !plan.Description.Equal(state.Description) {
		changes = append(changes, "--description", plan.Description.ValueString())
	}
	if len(changes) > 0 {
		setArgs := append([]string{"spo", "group", "set", "--webUrl", siteURL, "--id", groupID}, changes...)
		if err := r.runner.Exec(ctx, setArgs...); err != nil {
			resp.Diagnostics.AddError("Failed to update site group", err.Error())
			return
		}
	}

	if !plan.PermissionLevel.IsUnknown() && !plan.PermissionLevel.Equal(state.PermissionLevel) {
		// removeroleassignment drops every level the group holds on the site,
		// which is at most the one recorded in state.
		if state.PermissionLevel.ValueString() != "" {
			if err := r.runner.Exec(ctx, "spo", "web", "roleassignment", "remove",
				"--webUrl", siteURL,
				"--principalId", groupID,
				"--force",
			); err != nil {
				resp.Diagnostics.AddError("Failed to remove the site group's permission level", err.Error())
				return
			}
		}
		if level := plan.PermissionLevel.ValueString(); level != "" {
			if err := r.runner.Exec(ctx, "spo", "web", "roleassignment", "add",
				"--webUrl", siteURL,
				"--principalId", groupID,
				"--roleDefinitionName", level,
			); err != nil {
				resp.Diagnostics.AddError("Failed to assign permission level to site group", err.Error())
				return
			}
		}
	}

	if knownInt(plan.OwnerGroupID) && !plan.OwnerGroupID.Equal(state.OwnerGroupID) {
		if err := setSiteGroupOwner(ctx, r.runner, siteURL, state.GroupID.ValueInt64(), plan.OwnerGroupID.ValueInt64()); err != nil {
			resp.Diagnostics.AddError("Failed to set the site group's owner", err.Error())
			return
		}
	}

	plan.ID = state.ID
	plan.GroupID = state.GroupID
	if plan.OwnerGroupID.IsUnknown() {
		plan.OwnerGroupID = state.OwnerGroupID
	}
	if plan.Description.IsUnknown() {
		plan.Description = state.Description
	}
	if plan.PermissionLevel.IsUnknown() {
		plan.PermissionLevel = state.PermissionLevel
	}
	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// ---- Delete ----

// Delete runs "m365 spo group remove" to remove the site group.
func (r *SiteGroupResource) Delete(ctx context.Context, req resource.DeleteRequest, resp *resource.DeleteResponse) {
	var state SiteGroupModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}

	err := r.runner.Exec(ctx, "spo", "group", "remove",
		"--webUrl", state.SiteURL.ValueString(),
		"--id", fmt.Sprintf("%d", state.GroupID.ValueInt64()),
		"--force",
	)
	if err != nil && !alreadyRemoved(ctx, r.runner, err, "spo", "group", "get",
		"--webUrl", state.SiteURL.ValueString(), "--id", fmt.Sprintf("%d", state.GroupID.ValueInt64())) {
		resp.Diagnostics.AddError("Failed to remove site group", err.Error())
	}
}

// ---- Import ----

// ImportState imports an existing site group by "<site_url>|<group_id>".
// permission_level isn't returned by spo group get, so it comes from the
// web's role assignments.
func (r *SiteGroupResource) ImportState(ctx context.Context, req resource.ImportStateRequest, resp *resource.ImportStateResponse) {
	siteURL, groupID, err := splitNumericImportID(req.ID, "group_id")
	if err != nil {
		resp.Diagnostics.AddError("Invalid import ID", err.Error())
		return
	}
	if r.runner == nil {
		resp.Diagnostics.AddError("Provider not configured", "The provider must be configured before resources can be imported.")
		return
	}

	groupJSON, err := r.runner.Run(ctx, "spo", "group", "get",
		"--webUrl", siteURL,
		"--id", fmt.Sprintf("%d", groupID),
	)
	if err != nil {
		resp.Diagnostics.AddError("Failed to read site group", err.Error())
		return
	}
	var group siteGroupResponse
	if err := json.Unmarshal(groupJSON, &group); err != nil {
		resp.Diagnostics.AddError("Failed to parse site group response",
			fmt.Sprintf("%s\nJSON: %s", err.Error(), string(groupJSON)))
		return
	}

	permissionLevel, err := r.permissionLevel(ctx, siteURL, groupID)
	if err != nil {
		resp.Diagnostics.AddError("Cannot import site group", err.Error())
		return
	}

	owner, err := siteGroupOwnerGroupID(ctx, r.runner, siteURL, groupID)
	if err != nil {
		resp.Diagnostics.AddError("Failed to read the site group's owner", err.Error())
		return
	}

	resp.Diagnostics.Append(resp.State.Set(ctx, SiteGroupModel{
		OwnerGroupID:    owner,
		ID:              types.StringValue(fmt.Sprintf("%s|%d", siteURL, groupID)),
		SiteURL:         types.StringValue(siteURL),
		Name:            types.StringValue(group.Title),
		Description:     types.StringValue(group.Description),
		PermissionLevel: types.StringValue(permissionLevel),
		GroupID:         types.Int64Value(groupID),
	})...)
}

// webRoleAssignmentsResponse matches the part of the JSON returned by
// `m365 spo web get --withPermissions` that lists who holds which roles.
type webRoleAssignmentsResponse struct {
	RoleAssignments []struct {
		Member struct {
			Id int64 `json:"Id"`
		} `json:"Member"`
		RoleDefinitionBindings []struct {
			Name   string `json:"Name"`
			Hidden bool   `json:"Hidden"`
		} `json:"RoleDefinitionBindings"`
	} `json:"RoleAssignments"`
}

// groupPermissionLevel returns the permission level assigned to a group on
// the web, or "" if it has none, which is what Create stores for a group with
// no permission_level. Hidden levels such as Limited Access are set by
// SharePoint itself and don't count. A group holding several levels is an
// error, because permission_level can only represent one and recording the
// wrong one could plan a replacement of the group.
func (w *webRoleAssignmentsResponse) groupPermissionLevel(groupID int64) (string, error) {
	var levels []string
	for _, assignment := range w.RoleAssignments {
		if assignment.Member.Id != groupID {
			continue
		}
		for _, binding := range assignment.RoleDefinitionBindings {
			if !binding.Hidden {
				levels = append(levels, binding.Name)
			}
		}
	}
	switch len(levels) {
	case 0:
		return "", nil
	case 1:
		return levels[0], nil
	}
	return "", fmt.Errorf("this group has %d permission levels (%s), but sharepoint_site_group can only manage one", len(levels), strings.Join(levels, ", "))
}

// siteGroupResponse matches the JSON returned by m365 spo group add/get.
type siteGroupResponse struct {
	Id          int    `json:"Id"`
	Title       string `json:"Title"`
	Description string `json:"Description"`
}

// setSiteGroupOwner makes another site group the owner of a group. It uses
// CSOM: REST's SetUserAsOwner only accepts users and silently ignores a
// group's ID.
func setSiteGroupOwner(ctx context.Context, runner *m365.Runner, siteURL string, groupID, ownerGroupID int64) error {
	_, err := csomProcessQuery(ctx, runner, siteURL,
		`<SetProperty Id="10" ObjectPathId="6" Name="Owner"><Parameter ObjectPathId="8" /></SetProperty><Method Name="Update" Id="11" ObjectPathId="6" />`,
		csomWebPaths+`<Property Id="4" ParentId="2" Name="SiteGroups" />`+
			fmt.Sprintf(`<Method Id="6" ParentId="4" Name="GetById"><Parameters><Parameter Type="Int32">%d</Parameter></Parameters></Method>`, groupID)+
			fmt.Sprintf(`<Method Id="8" ParentId="4" Name="GetById"><Parameters><Parameter Type="Int32">%d</Parameter></Parameters></Method>`, ownerGroupID))
	return err
}

// siteGroupOwnerGroupID returns the ID of the site group that owns a group,
// or null if a user owns it.
func siteGroupOwnerGroupID(ctx context.Context, runner *m365.Runner, siteURL string, groupID int64) (types.Int64, error) {
	out, err := runner.Request(ctx, "get",
		fmt.Sprintf("%s/_api/web/sitegroups/GetById(%d)/Owner?$select=Id,PrincipalType", strings.TrimRight(siteURL, "/"), groupID), nil, nil)
	if err != nil {
		return types.Int64Null(), err
	}
	var owner struct {
		Id            int64 `json:"Id"`
		PrincipalType int   `json:"PrincipalType"`
	}
	if err := json.Unmarshal(out, &owner); err != nil {
		return types.Int64Null(), fmt.Errorf("parsing site group owner: %w\nJSON: %s", err, out)
	}
	if owner.PrincipalType != principalTypeSharePointGroup {
		return types.Int64Null(), nil
	}
	return types.Int64Value(owner.Id), nil
}

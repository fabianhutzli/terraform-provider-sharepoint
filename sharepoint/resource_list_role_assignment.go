package sharepoint

import (
	"context"
	"encoding/json"
	"fmt"
	"strconv"
	"strings"

	"github.com/fabianhutzli/terraform-provider-sharepoint/internal/m365"
	"github.com/hashicorp/terraform-plugin-framework-validators/resourcevalidator"
	"github.com/hashicorp/terraform-plugin-framework-validators/stringvalidator"
	"github.com/hashicorp/terraform-plugin-framework/path"
	"github.com/hashicorp/terraform-plugin-framework/resource"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/int64planmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/planmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/stringplanmodifier"
	"github.com/hashicorp/terraform-plugin-framework/schema/validator"
	"github.com/hashicorp/terraform-plugin-framework/types"
)

var _ resource.Resource = &ListRoleAssignmentResource{}
var _ resource.ResourceWithImportState = &ListRoleAssignmentResource{}
var _ resource.ResourceWithConfigValidators = &ListRoleAssignmentResource{}

// ListRoleAssignmentResource grants one permission level on a list to one
// principal.
type ListRoleAssignmentResource struct {
	runner *m365.Runner
}

// NewListRoleAssignmentResource returns a new sharepoint_list_role_assignment resource.
func NewListRoleAssignmentResource() resource.Resource {
	return &ListRoleAssignmentResource{}
}

type ListRoleAssignmentModel struct {
	ID                 types.String `tfsdk:"id"`
	WebURL             types.String `tfsdk:"web_url"`
	ListID             types.String `tfsdk:"list_id"`
	GroupID            types.Int64  `tfsdk:"group_id"`
	EntraGroupID       types.String `tfsdk:"entra_group_id"`
	UserPrincipalName  types.String `tfsdk:"user_principal_name"`
	RoleDefinitionID   types.Int64  `tfsdk:"role_definition_id"`
	RoleDefinitionName types.String `tfsdk:"role_definition_name"`
	PrincipalID        types.Int64  `tfsdk:"principal_id"`
}

// Metadata sets the resource type name.
func (r *ListRoleAssignmentResource) Metadata(_ context.Context, req resource.MetadataRequest, resp *resource.MetadataResponse) {
	resp.TypeName = req.ProviderTypeName + "_list_role_assignment"
}

// Schema defines the resource's Terraform schema.
func (r *ListRoleAssignmentResource) Schema(_ context.Context, _ resource.SchemaRequest, resp *resource.SchemaResponse) {
	replaceString := []planmodifier.String{stringplanmodifier.UseStateForUnknown(), stringplanmodifier.RequiresReplace()}
	replaceInt := []planmodifier.Int64{int64planmodifier.UseStateForUnknown(), int64planmodifier.RequiresReplace()}
	resp.Schema = schema.Schema{
		Description: "Grants one permission level on a list or library to one principal: a SharePoint group, an Entra group or a user " +
			"(m365 spo list roleassignment add). The list needs its own permissions, see sharepoint_list_role_inheritance. Destroying it " +
			"removes only this permission level from the principal; its other levels on the list stay. A principal that already holds the " +
			"level, for example from the copy made when inheritance was broken, is adopted, and destroying the resource removes the level from it.",
		Attributes: map[string]schema.Attribute{
			"id": schema.StringAttribute{
				Computed:      true,
				Description:   "Composite resource ID: <web_url>|<list_id>|<principal_id>|<role_definition_id>.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.UseStateForUnknown()},
			},
			"web_url": schema.StringAttribute{
				Required:      true,
				Description:   "Full URL of the site that holds the list.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.RequiresReplace()},
			},
			"list_id": schema.StringAttribute{
				Required:      true,
				Description:   "ID (GUID) of the list, e.g. sharepoint_list.x.id.",
				Validators:    []validator.String{stringvalidator.RegexMatches(guidPattern, "must be a GUID")},
				PlanModifiers: []planmodifier.String{stringplanmodifier.RequiresReplace()},
			},
			"group_id": schema.Int64Attribute{
				Optional:      true,
				Computed:      true,
				Description:   "Numeric ID of a SharePoint site group. Specify one of group_id, entra_group_id and user_principal_name.",
				PlanModifiers: replaceInt,
			},
			"entra_group_id": schema.StringAttribute{
				Optional:      true,
				Computed:      true,
				Description:   "Object ID of an Entra group. Specify one of group_id, entra_group_id and user_principal_name.",
				Validators:    []validator.String{stringvalidator.RegexMatches(guidPattern, "must be a GUID")},
				PlanModifiers: replaceString,
			},
			"user_principal_name": schema.StringAttribute{
				Optional:      true,
				Computed:      true,
				Description:   "UPN of a user. Specify one of group_id, entra_group_id and user_principal_name.",
				PlanModifiers: replaceString,
			},
			"role_definition_id": schema.Int64Attribute{
				Optional: true,
				Computed: true,
				Description: "Numeric ID of the permission level, e.g. from the sharepoint_role_definition data source. Specify " +
					"role_definition_id or role_definition_name.",
				PlanModifiers: replaceInt,
			},
			"role_definition_name": schema.StringAttribute{
				Optional:      true,
				Computed:      true,
				Description:   "Name of the permission level, e.g. Read. Specify role_definition_id or role_definition_name.",
				PlanModifiers: replaceString,
			},
			"principal_id": schema.Int64Attribute{
				Computed:      true,
				Description:   "Numeric ID of the principal on the site.",
				PlanModifiers: []planmodifier.Int64{int64planmodifier.UseStateForUnknown()},
			},
		},
	}
}

// ConfigValidators requires exactly one principal and one permission level.
func (r *ListRoleAssignmentResource) ConfigValidators(_ context.Context) []resource.ConfigValidator {
	return []resource.ConfigValidator{
		resourcevalidator.ExactlyOneOf(path.MatchRoot("group_id"), path.MatchRoot("entra_group_id"), path.MatchRoot("user_principal_name")),
		resourcevalidator.ExactlyOneOf(path.MatchRoot("role_definition_id"), path.MatchRoot("role_definition_name")),
	}
}

// Configure receives the shared *m365.Runner from the provider.
func (r *ListRoleAssignmentResource) Configure(_ context.Context, req resource.ConfigureRequest, resp *resource.ConfigureResponse) {
	r.runner = runnerFromProviderData(req.ProviderData, &resp.Diagnostics)
}

// Create runs "m365 spo list roleassignment add".
func (r *ListRoleAssignmentResource) Create(ctx context.Context, req resource.CreateRequest, resp *resource.CreateResponse) {
	var plan ListRoleAssignmentModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	if resp.Diagnostics.HasError() {
		return
	}

	args := []string{"spo", "list", "roleassignment", "add",
		"--webUrl", plan.WebURL.ValueString(), "--listId", plan.ListID.ValueString()}
	switch {
	case knownInt(plan.GroupID):
		args = append(args, "--principalId", strconv.FormatInt(plan.GroupID.ValueInt64(), 10))
	case knownString(plan.EntraGroupID):
		args = append(args, "--entraGroupId", strings.ToLower(plan.EntraGroupID.ValueString()))
	default:
		args = append(args, "--upn", plan.UserPrincipalName.ValueString())
	}
	if knownInt(plan.RoleDefinitionID) {
		args = append(args, "--roleDefinitionId", strconv.FormatInt(plan.RoleDefinitionID.ValueInt64(), 10))
	} else {
		args = append(args, "--roleDefinitionName", plan.RoleDefinitionName.ValueString())
	}
	if err := r.runner.Exec(ctx, args...); err != nil {
		resp.Diagnostics.AddError("Failed to add list role assignment", err.Error())
		return
	}

	assignments, err := listRoleAssignments(ctx, r.runner, plan.WebURL.ValueString(), plan.ListID.ValueString())
	if err != nil {
		resp.Diagnostics.AddError("Failed to read list permissions", err.Error())
		return
	}
	found := plan.find(assignments)
	if found == nil {
		resp.Diagnostics.AddError("List role assignment not found after adding it",
			"m365 spo list roleassignment add succeeded, but the list's permissions don't show it.")
		return
	}
	plan.record(found)
	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// Read checks the principal still holds the permission level on the list.
func (r *ListRoleAssignmentResource) Read(ctx context.Context, req resource.ReadRequest, resp *resource.ReadResponse) {
	var state ListRoleAssignmentModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}
	assignments, err := listRoleAssignments(ctx, r.runner, state.WebURL.ValueString(), state.ListID.ValueString())
	if m365.IsNotFound(err) {
		resp.State.RemoveResource(ctx)
		return
	}
	if err != nil {
		resp.Diagnostics.AddError("Failed to read list permissions", err.Error())
		return
	}
	found := state.find(assignments)
	if found == nil {
		resp.State.RemoveResource(ctx)
		return
	}
	state.record(found)
	resp.Diagnostics.Append(resp.State.Set(ctx, state)...)
}

// Update is never called: every configurable attribute requires replacement.
func (r *ListRoleAssignmentResource) Update(_ context.Context, _ resource.UpdateRequest, resp *resource.UpdateResponse) {
	resp.Diagnostics.AddError("Update not supported", "All sharepoint_list_role_assignment attributes require replacement.")
}

// Delete removes this one permission level from the principal.
func (r *ListRoleAssignmentResource) Delete(ctx context.Context, req resource.DeleteRequest, resp *resource.DeleteResponse) {
	var state ListRoleAssignmentModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}
	url := fmt.Sprintf("%s/_api/web/lists(guid'%s')/roleassignments/removeroleassignment(principalid=%d,roledefid=%d)",
		strings.TrimRight(state.WebURL.ValueString(), "/"), state.ListID.ValueString(),
		state.PrincipalID.ValueInt64(), state.RoleDefinitionID.ValueInt64())
	if _, err := r.runner.Request(ctx, "post", url, nil, nil); err != nil && !alreadyRemoved(ctx, r.runner, err,
		"spo", "list", "get", "--webUrl", state.WebURL.ValueString(), "--id", state.ListID.ValueString()) {
		resp.Diagnostics.AddError("Failed to remove list role assignment", err.Error())
	}
}

// ImportState imports by "<web_url>|<list_id>|<principal_id>|<role_definition_id>".
func (r *ListRoleAssignmentResource) ImportState(ctx context.Context, req resource.ImportStateRequest, resp *resource.ImportStateResponse) {
	parts := strings.Split(req.ID, "|")
	if len(parts) != 4 {
		resp.Diagnostics.AddError("Invalid import ID",
			fmt.Sprintf(`expected "<web_url>|<list_id>|<principal_id>|<role_definition_id>", got %q`, req.ID))
		return
	}
	webURL, err := siteURLFromImportID(parts[0])
	listID := strings.ToLower(strings.Trim(parts[1], "{}"))
	principalID, errP := strconv.ParseInt(parts[2], 10, 64)
	roleID, errR := strconv.ParseInt(parts[3], 10, 64)
	if err != nil || !guidPattern.MatchString(listID) || errP != nil || errR != nil {
		resp.Diagnostics.AddError("Invalid import ID",
			fmt.Sprintf(`expected "<web_url>|<list_id>|<principal_id>|<role_definition_id>" with a GUID and two numbers, got %q`, req.ID))
		return
	}
	if r.runner == nil {
		resp.Diagnostics.AddError("Provider not configured", "The provider must be configured before resources can be imported.")
		return
	}

	assignments, err := listRoleAssignments(ctx, r.runner, webURL, listID)
	if err != nil {
		resp.Diagnostics.AddError("Failed to read list permissions", err.Error())
		return
	}
	model := ListRoleAssignmentModel{
		WebURL:            types.StringValue(webURL),
		ListID:            types.StringValue(listID),
		GroupID:           types.Int64Null(),
		EntraGroupID:      types.StringNull(),
		UserPrincipalName: types.StringNull(),
		PrincipalID:       types.Int64Value(principalID),
		RoleDefinitionID:  types.Int64Value(roleID),
	}
	found := model.find(assignments)
	if found == nil {
		resp.Diagnostics.AddError("Cannot import list role assignment",
			fmt.Sprintf("Principal %d doesn't hold permission level %d on the list.", principalID, roleID))
		return
	}
	switch found.member.PrincipalType {
	case principalTypeSharePointGroup:
		model.GroupID = types.Int64Value(principalID)
	default:
		if id, ok := entraGroupIDFromLogin(found.member.LoginName); ok {
			model.EntraGroupID = types.StringValue(id)
		} else if upn, ok := upnFromLogin(found.member.LoginName); ok {
			model.UserPrincipalName = types.StringValue(upn)
		} else {
			resp.Diagnostics.AddError("Cannot import list role assignment",
				fmt.Sprintf("Principal %d (%s) isn't a SharePoint group, an Entra group or a user.", principalID, found.member.LoginName))
			return
		}
	}
	model.record(found)
	resp.Diagnostics.Append(resp.State.Set(ctx, model)...)
}

// principalTypeSharePointGroup is SharePoint's PrincipalType for a site group.
const principalTypeSharePointGroup = 8

// roleAssignment is one principal's role binding on a list.
type roleAssignment struct {
	principalID int64
	member      roleAssignmentMember
	roleID      int64
	roleName    string
}

type roleAssignmentMember struct {
	Id            int64  `json:"Id"`
	LoginName     string `json:"LoginName"`
	PrincipalType int    `json:"PrincipalType"`
}

// listRoleAssignments returns every principal's role bindings on a list,
// one entry per binding. It uses the REST API directly: `m365 spo list get
// --withPermissions` also expands VersionPolicies, which SharePoint refuses
// for anything but a document library.
func listRoleAssignments(ctx context.Context, runner *m365.Runner, webURL, listID string) ([]roleAssignment, error) {
	url := fmt.Sprintf("%s/_api/web/lists(guid'%s')/roleassignments?$expand=Member,RoleDefinitionBindings",
		strings.TrimRight(webURL, "/"), listID)
	out, err := runner.Request(ctx, "get", url, nil, nil)
	if err != nil {
		return nil, err
	}
	var list struct {
		RoleAssignments []struct {
			PrincipalId            int64                `json:"PrincipalId"`
			Member                 roleAssignmentMember `json:"Member"`
			RoleDefinitionBindings []struct {
				Id   int64  `json:"Id"`
				Name string `json:"Name"`
			} `json:"RoleDefinitionBindings"`
		} `json:"value"`
	}
	if err := json.Unmarshal(out, &list); err != nil {
		return nil, fmt.Errorf("parsing list permissions: %w\nJSON: %s", err, out)
	}
	var result []roleAssignment
	for _, a := range list.RoleAssignments {
		for _, b := range a.RoleDefinitionBindings {
			result = append(result, roleAssignment{principalID: a.PrincipalId, member: a.Member, roleID: b.Id, roleName: b.Name})
		}
	}
	return result, nil
}

// find returns the binding this resource stands for. Once created, it is
// found by principal_id and role_definition_id; before that, by the
// configured principal and permission level.
func (m *ListRoleAssignmentModel) find(assignments []roleAssignment) *roleAssignment {
	for i := range assignments {
		a := &assignments[i]
		if !m.matchesPrincipal(a) {
			continue
		}
		if knownInt(m.RoleDefinitionID) {
			if a.roleID == m.RoleDefinitionID.ValueInt64() {
				return a
			}
		} else if a.roleName == m.RoleDefinitionName.ValueString() {
			return a
		}
	}
	return nil
}

func (m *ListRoleAssignmentModel) matchesPrincipal(a *roleAssignment) bool {
	switch {
	case knownInt(m.PrincipalID):
		return a.principalID == m.PrincipalID.ValueInt64()
	case knownInt(m.GroupID):
		return a.principalID == m.GroupID.ValueInt64()
	default:
		return principalMatches(a.member.LoginName, m.UserPrincipalName.ValueString(), m.EntraGroupID.ValueString())
	}
}

// record stores what SharePoint reports for the binding.
func (m *ListRoleAssignmentModel) record(a *roleAssignment) {
	m.PrincipalID = types.Int64Value(a.principalID)
	m.RoleDefinitionID = types.Int64Value(a.roleID)
	m.RoleDefinitionName = types.StringValue(a.roleName)
	if !knownInt(m.GroupID) {
		m.GroupID = types.Int64Null()
	}
	if !knownString(m.EntraGroupID) {
		m.EntraGroupID = types.StringNull()
	}
	if !knownString(m.UserPrincipalName) {
		m.UserPrincipalName = types.StringNull()
	}
	m.ID = types.StringValue(fmt.Sprintf("%s|%s|%d|%d", m.WebURL.ValueString(), strings.ToLower(m.ListID.ValueString()), a.principalID, a.roleID))
}

func knownInt(v types.Int64) bool     { return !v.IsNull() && !v.IsUnknown() }
func knownString(v types.String) bool { return !v.IsNull() && !v.IsUnknown() && v.ValueString() != "" }

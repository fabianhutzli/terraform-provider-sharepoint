package sharepoint

import (
	"context"
	"encoding/json"
	"fmt"
	"strings"

	"github.com/fabianhutzli/terraform-provider-sharepoint/internal/m365"
	"github.com/hashicorp/terraform-plugin-framework-validators/stringvalidator"
	"github.com/hashicorp/terraform-plugin-framework/resource"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/booldefault"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/planmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/stringplanmodifier"
	"github.com/hashicorp/terraform-plugin-framework/schema/validator"
	"github.com/hashicorp/terraform-plugin-framework/types"
)

var _ resource.Resource = &ListRoleInheritanceResource{}
var _ resource.ResourceWithImportState = &ListRoleInheritanceResource{}

// ListRoleInheritanceResource gives a list its own permissions, breaking
// inheritance from the site.
type ListRoleInheritanceResource struct {
	runner *m365.Runner
}

// NewListRoleInheritanceResource returns a new
// sharepoint_list_role_inheritance resource.
func NewListRoleInheritanceResource() resource.Resource {
	return &ListRoleInheritanceResource{}
}

type ListRoleInheritanceModel struct {
	ID                  types.String `tfsdk:"id"`
	WebURL              types.String `tfsdk:"web_url"`
	ListID              types.String `tfsdk:"list_id"`
	CopyRoleAssignments types.Bool   `tfsdk:"copy_role_assignments"`
	ResetOnDestroy      types.Bool   `tfsdk:"reset_on_destroy"`
}

// Metadata sets the resource type name.
func (r *ListRoleInheritanceResource) Metadata(_ context.Context, req resource.MetadataRequest, resp *resource.MetadataResponse) {
	resp.TypeName = req.ProviderTypeName + "_list_role_inheritance"
}

// Schema defines the resource's Terraform schema.
func (r *ListRoleInheritanceResource) Schema(_ context.Context, _ resource.SchemaRequest, resp *resource.SchemaResponse) {
	resp.Schema = schema.Schema{
		Description: "Gives a list or library its own permissions by breaking permission inheritance from the site (m365 spo list roleinheritance break). " +
			"Manage the list's assignments with sharepoint_list_role_assignment. If the list inherits again, for example after someone reset it, " +
			"the next apply breaks inheritance again. A list that already has its own permissions is adopted as it is.",
		Attributes: map[string]schema.Attribute{
			"id": schema.StringAttribute{
				Computed:      true,
				Description:   "Composite resource ID: <web_url>|<list_id>.",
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
			"copy_role_assignments": schema.BoolAttribute{
				Optional: true,
				Computed: true,
				Default:  booldefault.StaticBool(true),
				Description: "Whether the list starts with a copy of the site's permissions. When false it starts with none, apart from the " +
					"administrators. Only used when inheritance is broken.",
			},
			"reset_on_destroy": schema.BoolAttribute{
				Optional: true,
				Computed: true,
				Default:  booldefault.StaticBool(false),
				Description: "Whether destroying this resource makes the list inherit the site's permissions again, dropping its own. " +
					"Defaults to false, which leaves the list's permissions as they are.",
			},
		},
	}
}

// Configure receives the shared *m365.Runner from the provider.
func (r *ListRoleInheritanceResource) Configure(_ context.Context, req resource.ConfigureRequest, resp *resource.ConfigureResponse) {
	r.runner = runnerFromProviderData(req.ProviderData, &resp.Diagnostics)
}

// Create breaks inheritance unless the list already has its own permissions.
func (r *ListRoleInheritanceResource) Create(ctx context.Context, req resource.CreateRequest, resp *resource.CreateResponse) {
	var plan ListRoleInheritanceModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	if resp.Diagnostics.HasError() {
		return
	}
	unique, err := listHasUniquePermissions(ctx, r.runner, plan.WebURL.ValueString(), plan.ListID.ValueString())
	if err != nil {
		resp.Diagnostics.AddError("Failed to read list", err.Error())
		return
	}
	if !unique {
		args := []string{"spo", "list", "roleinheritance", "break",
			"--webUrl", plan.WebURL.ValueString(), "--listId", plan.ListID.ValueString(), "--force"}
		if !plan.CopyRoleAssignments.ValueBool() {
			args = append(args, "--clearExistingPermissions")
		}
		if err := r.runner.Exec(ctx, args...); err != nil {
			resp.Diagnostics.AddError("Failed to break permission inheritance", err.Error())
			return
		}
	}
	plan.ID = types.StringValue(plan.WebURL.ValueString() + "|" + strings.ToLower(plan.ListID.ValueString()))
	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// Read removes the resource from state when the list inherits again, so the
// next apply breaks inheritance again.
func (r *ListRoleInheritanceResource) Read(ctx context.Context, req resource.ReadRequest, resp *resource.ReadResponse) {
	var state ListRoleInheritanceModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}
	unique, err := listHasUniquePermissions(ctx, r.runner, state.WebURL.ValueString(), state.ListID.ValueString())
	if m365.IsNotFound(err) {
		resp.State.RemoveResource(ctx)
		return
	}
	if err != nil {
		resp.Diagnostics.AddError("Failed to read list", err.Error())
		return
	}
	if !unique {
		resp.State.RemoveResource(ctx)
		return
	}
	resp.Diagnostics.Append(resp.State.Set(ctx, state)...)
}

// Update only records copy_role_assignments and reset_on_destroy.
func (r *ListRoleInheritanceResource) Update(ctx context.Context, req resource.UpdateRequest, resp *resource.UpdateResponse) {
	var plan, state ListRoleInheritanceModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}
	plan.ID = state.ID
	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// Delete resets inheritance only when reset_on_destroy is set.
func (r *ListRoleInheritanceResource) Delete(ctx context.Context, req resource.DeleteRequest, resp *resource.DeleteResponse) {
	var state ListRoleInheritanceModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() || !state.ResetOnDestroy.ValueBool() {
		return
	}
	if err := r.runner.Exec(ctx, "spo", "list", "roleinheritance", "reset",
		"--webUrl", state.WebURL.ValueString(), "--listId", state.ListID.ValueString(), "--force",
	); err != nil && !alreadyRemoved(ctx, r.runner, err,
		"spo", "list", "get", "--webUrl", state.WebURL.ValueString(), "--id", state.ListID.ValueString()) {
		resp.Diagnostics.AddError("Failed to reset permission inheritance", err.Error())
	}
}

// ImportState imports by "<web_url>|<list_id>".
func (r *ListRoleInheritanceResource) ImportState(ctx context.Context, req resource.ImportStateRequest, resp *resource.ImportStateResponse) {
	webURL, listID, err := splitImportID(req.ID, "list_id")
	if err != nil {
		resp.Diagnostics.AddError("Invalid import ID", err.Error())
		return
	}
	listID = strings.ToLower(strings.Trim(listID, "{}"))
	if !guidPattern.MatchString(listID) {
		resp.Diagnostics.AddError("Invalid import ID", fmt.Sprintf("expected the list's ID, a GUID, after the site URL, got %q", listID))
		return
	}
	resp.Diagnostics.Append(resp.State.Set(ctx, ListRoleInheritanceModel{
		ID:                  types.StringValue(webURL + "|" + listID),
		WebURL:              types.StringValue(webURL),
		ListID:              types.StringValue(listID),
		CopyRoleAssignments: types.BoolValue(true),
		ResetOnDestroy:      types.BoolValue(false),
	})...)
}

// listHasUniquePermissions reports whether a list has its own permissions.
func listHasUniquePermissions(ctx context.Context, runner *m365.Runner, webURL, listID string) (bool, error) {
	out, err := runner.Run(ctx, "spo", "list", "get", "--webUrl", webURL, "--id", listID,
		"--properties", "Id,HasUniqueRoleAssignments")
	if err != nil {
		return false, err
	}
	var list struct {
		HasUniqueRoleAssignments bool `json:"HasUniqueRoleAssignments"`
	}
	if err := json.Unmarshal(out, &list); err != nil {
		return false, fmt.Errorf("parsing list: %w\nJSON: %s", err, out)
	}
	return list.HasUniqueRoleAssignments, nil
}

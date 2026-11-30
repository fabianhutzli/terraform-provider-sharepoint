package sharepoint

import (
	"context"
	"encoding/json"
	"fmt"
	"slices"
	"sort"
	"strconv"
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

var _ resource.Resource = &SiteGroupEntraMembersResource{}
var _ resource.ResourceWithImportState = &SiteGroupEntraMembersResource{}

// SiteGroupEntraMembersResource manages the exact set of Entra groups in a
// SharePoint site group, leaving individual users alone.
type SiteGroupEntraMembersResource struct {
	runner *m365.Runner
}

// NewSiteGroupEntraMembersResource returns a new
// sharepoint_site_group_entra_members resource.
func NewSiteGroupEntraMembersResource() resource.Resource {
	return &SiteGroupEntraMembersResource{}
}

type SiteGroupEntraMembersModel struct {
	ID            types.String `tfsdk:"id"`
	SiteURL       types.String `tfsdk:"site_url"`
	GroupID       types.Int64  `tfsdk:"group_id"`
	EntraGroupIDs types.Set    `tfsdk:"entra_group_ids"`
}

// Metadata sets the resource type name.
func (r *SiteGroupEntraMembersResource) Metadata(_ context.Context, req resource.MetadataRequest, resp *resource.MetadataResponse) {
	resp.TypeName = req.ProviderTypeName + "_site_group_entra_members"
}

// Schema defines the resource's Terraform schema.
func (r *SiteGroupEntraMembersResource) Schema(_ context.Context, _ resource.SchemaRequest, resp *resource.SchemaResponse) {
	resp.Schema = schema.Schema{
		Description: "Manages the exact set of Entra groups (security groups and Microsoft 365 groups) that are members of a SharePoint site group. " +
			"Entra groups not in entra_group_ids are removed from the site group, including when the resource is created. Individual users " +
			"and other members are never touched. Don't combine it with sharepoint_site_group_member for the same site group: the two would " +
			"undo each other's changes. Destroying it removes the listed Entra groups from the site group.",
		Attributes: map[string]schema.Attribute{
			"id": schema.StringAttribute{
				Computed:      true,
				Description:   "Composite resource ID: <site_url>|<group_id>.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.UseStateForUnknown()},
			},
			"site_url": schema.StringAttribute{
				Required:      true,
				Description:   "Full URL of the site, e.g. https://contoso.sharepoint.com/sites/hr.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.RequiresReplace()},
			},
			"group_id": schema.Int64Attribute{
				Required:      true,
				Description:   "Numeric ID of the SharePoint site group, e.g. sharepoint_site_group.x.group_id or an ID from the sharepoint_site_associated_groups data source.",
				PlanModifiers: []planmodifier.Int64{int64planmodifier.RequiresReplace()},
			},
			"entra_group_ids": schema.SetAttribute{
				Required:    true,
				ElementType: types.StringType,
				Description: "Object IDs of the Entra groups that should be members. An empty set removes all Entra groups.",
				Validators: []validator.Set{setvalidator.ValueStringsAre(
					stringvalidator.RegexMatches(guidPattern, "must be a GUID"),
				)},
			},
		},
	}
}

// Configure receives the shared *m365.Runner from the provider.
func (r *SiteGroupEntraMembersResource) Configure(_ context.Context, req resource.ConfigureRequest, resp *resource.ConfigureResponse) {
	r.runner = runnerFromProviderData(req.ProviderData, &resp.Diagnostics)
}

// Create makes the site group's Entra groups match the configuration.
func (r *SiteGroupEntraMembersResource) Create(ctx context.Context, req resource.CreateRequest, resp *resource.CreateResponse) {
	var plan SiteGroupEntraMembersModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	if resp.Diagnostics.HasError() {
		return
	}
	if err := r.reconcile(ctx, &plan); err != nil {
		resp.Diagnostics.AddError("Failed to set the site group's Entra groups", err.Error())
		return
	}
	plan.ID = types.StringValue(fmt.Sprintf("%s|%d", plan.SiteURL.ValueString(), plan.GroupID.ValueInt64()))
	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// Read records the Entra groups currently in the site group.
func (r *SiteGroupEntraMembersResource) Read(ctx context.Context, req resource.ReadRequest, resp *resource.ReadResponse) {
	var state SiteGroupEntraMembersModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}
	current, err := r.currentEntraGroups(ctx, state.SiteURL.ValueString(), state.GroupID.ValueInt64())
	if m365.IsNotFound(err) {
		resp.State.RemoveResource(ctx)
		return
	}
	if err != nil {
		resp.Diagnostics.AddError("Failed to read site group members", err.Error())
		return
	}
	var prior []string
	resp.Diagnostics.Append(state.EntraGroupIDs.ElementsAs(ctx, &prior, false)...)
	set, diags := types.SetValueFrom(ctx, types.StringType, keepCase(current, prior))
	resp.Diagnostics.Append(diags...)
	state.EntraGroupIDs = set
	resp.Diagnostics.Append(resp.State.Set(ctx, state)...)
}

// Update adds and removes Entra groups to match the configuration.
func (r *SiteGroupEntraMembersResource) Update(ctx context.Context, req resource.UpdateRequest, resp *resource.UpdateResponse) {
	var plan, state SiteGroupEntraMembersModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}
	if err := r.reconcile(ctx, &plan); err != nil {
		resp.Diagnostics.AddError("Failed to update the site group's Entra groups", err.Error())
		return
	}
	plan.ID = state.ID
	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// Delete removes the Entra groups this resource manages.
func (r *SiteGroupEntraMembersResource) Delete(ctx context.Context, req resource.DeleteRequest, resp *resource.DeleteResponse) {
	var state SiteGroupEntraMembersModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}
	var ids []string
	resp.Diagnostics.Append(state.EntraGroupIDs.ElementsAs(ctx, &ids, false)...)
	if resp.Diagnostics.HasError() {
		return
	}
	for _, id := range ids {
		if err := r.removeMember(ctx, &state, id); err != nil && !r.memberGone(ctx, &state, id, err) {
			resp.Diagnostics.AddError("Failed to remove Entra group from site group", err.Error())
			return
		}
	}
}

// ImportState imports by "<site_url>|<group_id>"; Read records the members.
func (r *SiteGroupEntraMembersResource) ImportState(ctx context.Context, req resource.ImportStateRequest, resp *resource.ImportStateResponse) {
	siteURL, groupID, err := splitNumericImportID(req.ID, "group_id")
	if err != nil {
		resp.Diagnostics.AddError("Invalid import ID", err.Error())
		return
	}
	resp.Diagnostics.Append(resp.State.Set(ctx, SiteGroupEntraMembersModel{
		ID:            types.StringValue(fmt.Sprintf("%s|%d", siteURL, groupID)),
		SiteURL:       types.StringValue(siteURL),
		GroupID:       types.Int64Value(groupID),
		EntraGroupIDs: types.SetValueMust(types.StringType, nil),
	})...)
}

// reconcile adds the configured Entra groups that are missing and removes
// the ones that aren't configured.
func (r *SiteGroupEntraMembersResource) reconcile(ctx context.Context, plan *SiteGroupEntraMembersModel) error {
	var want []string
	if diags := plan.EntraGroupIDs.ElementsAs(ctx, &want, false); diags.HasError() {
		return fmt.Errorf("reading entra_group_ids: %v", diags)
	}
	current, err := r.currentEntraGroups(ctx, plan.SiteURL.ValueString(), plan.GroupID.ValueInt64())
	if err != nil {
		return err
	}
	add, remove := diffIDs(current, want)
	if len(add) > 0 {
		if err := r.runner.Exec(ctx, "spo", "group", "member", "add",
			"--webUrl", plan.SiteURL.ValueString(),
			"--groupId", strconv.FormatInt(plan.GroupID.ValueInt64(), 10),
			"--entraGroupIds", strings.Join(add, ","),
		); err != nil {
			return fmt.Errorf("adding %s: %w", strings.Join(add, ", "), err)
		}
	}
	for _, id := range remove {
		if err := r.removeMember(ctx, plan, id); err != nil && !m365.IsNotFound(err) {
			return fmt.Errorf("removing %s: %w", id, err)
		}
	}
	return nil
}

// removeMember removes one Entra group. The ID is lower-cased: the CLI finds
// the member by a case-sensitive match on its login, which SharePoint stores in
// lower case, and reports "not found" for an upper-case ID.
func (r *SiteGroupEntraMembersResource) removeMember(ctx context.Context, m *SiteGroupEntraMembersModel, entraGroupID string) error {
	return r.runner.Exec(ctx, "spo", "group", "member", "remove",
		"--webUrl", m.SiteURL.ValueString(),
		"--groupId", strconv.FormatInt(m.GroupID.ValueInt64(), 10),
		"--entraGroupId", strings.ToLower(entraGroupID),
		"--force",
	)
}

// memberGone reports whether a failed removeMember can be ignored because the
// Entra group is no longer in the site group, or the site group or its site
// is gone. The CLI reports all of these as "[object Object]".
func (r *SiteGroupEntraMembersResource) memberGone(ctx context.Context, m *SiteGroupEntraMembersModel, entraGroupID string, removeErr error) bool {
	if m365.IsNotFound(removeErr) {
		return true
	}
	if ctx.Err() != nil {
		return false
	}
	current, err := r.currentEntraGroups(ctx, m.SiteURL.ValueString(), m.GroupID.ValueInt64())
	if err != nil {
		return m365.IsNotFound(err)
	}
	return !slices.Contains(current, strings.ToLower(entraGroupID))
}

// currentEntraGroups returns the IDs of the Entra groups in a site group, in
// lower case.
func (r *SiteGroupEntraMembersResource) currentEntraGroups(ctx context.Context, siteURL string, groupID int64) ([]string, error) {
	out, err := r.runner.Run(ctx, "spo", "group", "member", "list",
		"--webUrl", siteURL, "--groupId", strconv.FormatInt(groupID, 10))
	if err != nil {
		return nil, err
	}
	var members []struct {
		LoginName string `json:"LoginName"`
	}
	if err := json.Unmarshal(out, &members); err != nil {
		return nil, fmt.Errorf("parsing site group members: %w\nJSON: %s", err, out)
	}
	ids := []string{}
	for _, m := range members {
		if id, ok := entraGroupIDFromLogin(m.LoginName); ok {
			ids = append(ids, id)
		}
	}
	sort.Strings(ids)
	return ids, nil
}

// diffIDs returns the IDs in want but not in current, and the ones in
// current but not in want, ignoring case.
func diffIDs(current, want []string) (add, remove []string) {
	have := map[string]bool{}
	for _, id := range current {
		have[strings.ToLower(id)] = true
	}
	wanted := map[string]bool{}
	for _, id := range want {
		id = strings.ToLower(id)
		wanted[id] = true
		if !have[id] {
			add = append(add, id)
		}
	}
	for _, id := range current {
		if !wanted[strings.ToLower(id)] {
			remove = append(remove, id)
		}
	}
	sort.Strings(add)
	sort.Strings(remove)
	return add, remove
}

// keepCase returns ids, using the spelling in prior for any ID it holds in
// another case, so an upper-case GUID in configuration doesn't show as a
// change.
func keepCase(ids, prior []string) []string {
	byLower := map[string]string{}
	for _, p := range prior {
		byLower[strings.ToLower(p)] = p
	}
	out := make([]string, len(ids))
	for i, id := range ids {
		if p, ok := byLower[strings.ToLower(id)]; ok {
			out[i] = p
		} else {
			out[i] = id
		}
	}
	return out
}

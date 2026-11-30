package sharepoint

import (
	"context"
	"encoding/json"
	"fmt"
	"strings"

	"github.com/fabianhutzli/terraform-provider-sharepoint/internal/m365"
	"github.com/hashicorp/terraform-plugin-framework-validators/resourcevalidator"
	"github.com/hashicorp/terraform-plugin-framework-validators/stringvalidator"
	"github.com/hashicorp/terraform-plugin-framework/path"
	"github.com/hashicorp/terraform-plugin-framework/resource"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/planmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/stringplanmodifier"
	"github.com/hashicorp/terraform-plugin-framework/schema/validator"
	"github.com/hashicorp/terraform-plugin-framework/types"
)

var _ resource.Resource = &SiteAdminResource{}
var _ resource.ResourceWithImportState = &SiteAdminResource{}
var _ resource.ResourceWithConfigValidators = &SiteAdminResource{}

// SiteAdminResource makes a user or Entra group an additional site
// collection administrator.
type SiteAdminResource struct {
	runner *m365.Runner
}

// NewSiteAdminResource returns a new sharepoint_site_admin resource.
func NewSiteAdminResource() resource.Resource {
	return &SiteAdminResource{}
}

type SiteAdminModel struct {
	ID                types.String `tfsdk:"id"`
	SiteURL           types.String `tfsdk:"site_url"`
	UserPrincipalName types.String `tfsdk:"user_principal_name"`
	EntraGroupID      types.String `tfsdk:"entra_group_id"`
	LoginName         types.String `tfsdk:"login_name"`
}

// Metadata sets the resource type name.
func (r *SiteAdminResource) Metadata(_ context.Context, req resource.MetadataRequest, resp *resource.MetadataResponse) {
	resp.TypeName = req.ProviderTypeName + "_site_admin"
}

// Schema defines the resource's Terraform schema.
func (r *SiteAdminResource) Schema(_ context.Context, _ resource.SchemaRequest, resp *resource.SchemaResponse) {
	resp.Schema = schema.Schema{
		Description: "Makes a user or an Entra group an additional site collection administrator (m365 spo site admin add). " +
			"It only manages this one administrator and leaves the others alone, including the primary administrator, which " +
			"the site's owner attribute sets when it is created. Destroying it removes the administrator again.",
		Attributes: map[string]schema.Attribute{
			"id": schema.StringAttribute{
				Computed:      true,
				Description:   "Composite resource ID: <site_url>|<user_principal_name or entra_group_id>.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.UseStateForUnknown()},
			},
			"site_url": schema.StringAttribute{
				Required:      true,
				Description:   "Full URL of the site, e.g. https://contoso.sharepoint.com/sites/hr.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.RequiresReplace()},
			},
			"user_principal_name": schema.StringAttribute{
				Optional:      true,
				Description:   "UPN of the user to make an administrator, e.g. admin@contoso.com. Specify user_principal_name or entra_group_id.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.RequiresReplace()},
			},
			"entra_group_id": schema.StringAttribute{
				Optional:      true,
				Description:   "Object ID of the Entra group to make an administrator. Specify user_principal_name or entra_group_id.",
				Validators:    []validator.String{stringvalidator.RegexMatches(guidPattern, "must be a GUID")},
				PlanModifiers: []planmodifier.String{stringplanmodifier.RequiresReplace()},
			},
			"login_name": schema.StringAttribute{
				Computed:      true,
				Description:   "SharePoint login name of the administrator, e.g. i:0#.f|membership|admin@contoso.com.",
				PlanModifiers: []planmodifier.String{stringplanmodifier.UseStateForUnknown()},
			},
		},
	}
}

// ConfigValidators requires exactly one principal.
func (r *SiteAdminResource) ConfigValidators(_ context.Context) []resource.ConfigValidator {
	return []resource.ConfigValidator{
		resourcevalidator.ExactlyOneOf(path.MatchRoot("user_principal_name"), path.MatchRoot("entra_group_id")),
	}
}

// Configure receives the shared *m365.Runner from the provider.
func (r *SiteAdminResource) Configure(_ context.Context, req resource.ConfigureRequest, resp *resource.ConfigureResponse) {
	r.runner = runnerFromProviderData(req.ProviderData, &resp.Diagnostics)
}

// principalArgs returns the CLI options naming the administrator.
func (m *SiteAdminModel) principalArgs() []string {
	if upn := m.UserPrincipalName.ValueString(); upn != "" {
		return []string{"--userName", upn}
	}
	return []string{"--groupId", strings.ToLower(m.EntraGroupID.ValueString())}
}

// principalKey is the part of the ID after the site URL.
func (m *SiteAdminModel) principalKey() string {
	if upn := m.UserPrincipalName.ValueString(); upn != "" {
		return upn
	}
	return strings.ToLower(m.EntraGroupID.ValueString())
}

// Create runs "m365 spo site admin add".
func (r *SiteAdminResource) Create(ctx context.Context, req resource.CreateRequest, resp *resource.CreateResponse) {
	var plan SiteAdminModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	if resp.Diagnostics.HasError() {
		return
	}

	args := append([]string{"spo", "site", "admin", "add", "--siteUrl", plan.SiteURL.ValueString()}, plan.principalArgs()...)
	if err := r.runner.Exec(ctx, args...); err != nil {
		resp.Diagnostics.AddError("Failed to add site administrator", err.Error())
		return
	}

	admin, err := r.findAdmin(ctx, &plan)
	if err != nil {
		resp.Diagnostics.AddError("Failed to read site administrators", err.Error())
		return
	}
	if admin == nil {
		resp.Diagnostics.AddError("Site administrator not found after adding it",
			"m365 spo site admin add succeeded, but the principal isn't among the site's administrators.")
		return
	}

	plan.ID = types.StringValue(plan.SiteURL.ValueString() + "|" + plan.principalKey())
	plan.LoginName = types.StringValue(admin.LoginName)
	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// Read checks the principal is still a site administrator.
func (r *SiteAdminResource) Read(ctx context.Context, req resource.ReadRequest, resp *resource.ReadResponse) {
	var state SiteAdminModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}

	admin, err := r.findAdmin(ctx, &state)
	if m365.IsNotFound(err) {
		resp.State.RemoveResource(ctx)
		return
	}
	if err != nil {
		resp.Diagnostics.AddError("Failed to read site administrators", err.Error())
		return
	}
	if admin == nil {
		resp.State.RemoveResource(ctx)
		return
	}
	state.LoginName = types.StringValue(admin.LoginName)
	resp.Diagnostics.Append(resp.State.Set(ctx, state)...)
}

// Update is never called: every configurable attribute requires replacement.
func (r *SiteAdminResource) Update(_ context.Context, _ resource.UpdateRequest, resp *resource.UpdateResponse) {
	resp.Diagnostics.AddError("Update not supported", "All sharepoint_site_admin attributes require replacement.")
}

// Delete runs "m365 spo site admin remove".
func (r *SiteAdminResource) Delete(ctx context.Context, req resource.DeleteRequest, resp *resource.DeleteResponse) {
	var state SiteAdminModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}
	args := append([]string{"spo", "site", "admin", "remove", "--siteUrl", state.SiteURL.ValueString()}, state.principalArgs()...)
	args = append(args, "--force")
	if err := r.runner.Exec(ctx, args...); err != nil && !alreadyRemoved(ctx, r.runner, err, siteGetArgs(state.SiteURL.ValueString())...) {
		resp.Diagnostics.AddError("Failed to remove site administrator", err.Error())
	}
}

// ImportState imports an administrator by "<site_url>|<upn or entra group id>".
func (r *SiteAdminResource) ImportState(ctx context.Context, req resource.ImportStateRequest, resp *resource.ImportStateResponse) {
	siteURL, principal, err := splitImportID(req.ID, "user_principal_name or entra_group_id")
	if err != nil {
		resp.Diagnostics.AddError("Invalid import ID", err.Error())
		return
	}
	model := SiteAdminModel{
		ID:                types.StringValue(siteURL + "|" + principal),
		SiteURL:           types.StringValue(siteURL),
		UserPrincipalName: types.StringNull(),
		EntraGroupID:      types.StringNull(),
		LoginName:         types.StringNull(),
	}
	if guidPattern.MatchString(principal) {
		model.EntraGroupID = types.StringValue(strings.ToLower(principal))
		model.ID = types.StringValue(siteURL + "|" + strings.ToLower(principal))
	} else {
		model.UserPrincipalName = types.StringValue(principal)
	}
	resp.Diagnostics.Append(resp.State.Set(ctx, model)...)
}

// siteAdminResponse is an administrator from `m365 spo site admin list`.
type siteAdminResponse struct {
	Id             int    `json:"Id"`
	LoginName      string `json:"LoginName"`
	IsPrimaryAdmin bool   `json:"IsPrimaryAdmin"`
}

// findAdmin returns the administrator m names, or nil if it isn't one.
func (r *SiteAdminResource) findAdmin(ctx context.Context, m *SiteAdminModel) (*siteAdminResponse, error) {
	out, err := r.runner.Run(ctx, "spo", "site", "admin", "list", "--siteUrl", m.SiteURL.ValueString())
	if err != nil {
		return nil, err
	}
	var admins []siteAdminResponse
	if err := json.Unmarshal(out, &admins); err != nil {
		return nil, fmt.Errorf("parsing site administrators: %w\nJSON: %s", err, out)
	}
	for i := range admins {
		if principalMatches(admins[i].LoginName, m.UserPrincipalName.ValueString(), m.EntraGroupID.ValueString()) {
			return &admins[i], nil
		}
	}
	return nil, nil
}

package sharepoint

import (
	"context"
	"encoding/json"
	"fmt"
	"sort"
	"strings"

	"github.com/fabianhutzli/terraform-provider-sharepoint/internal/m365"
	"github.com/hashicorp/terraform-plugin-framework/diag"
	"github.com/hashicorp/terraform-plugin-framework/path"
	"github.com/hashicorp/terraform-plugin-framework/resource"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/boolplanmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/planmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/setplanmodifier"
	"github.com/hashicorp/terraform-plugin-framework/resource/schema/stringplanmodifier"
	"github.com/hashicorp/terraform-plugin-framework/types"
)

var _ resource.Resource = &SiteMultilingualResource{}
var _ resource.ResourceWithImportState = &SiteMultilingualResource{}

// multilingualPagesFeature is the web feature that lets pages and news be
// translated ("Enable pages and news to be translated into multiple languages").
const multilingualPagesFeature = "24611c05-ee19-45da-955f-6602264abaf8"

// SiteMultilingualResource manages a site's alternate languages and page
// translation.
type SiteMultilingualResource struct {
	runner *m365.Runner
}

// NewSiteMultilingualResource returns a new sharepoint_site_multilingual resource.
func NewSiteMultilingualResource() resource.Resource {
	return &SiteMultilingualResource{}
}

type SiteMultilingualModel struct {
	ID                 types.String `tfsdk:"id"`
	WebURL             types.String `tfsdk:"web_url"`
	Enabled            types.Bool   `tfsdk:"enabled"`
	AlternateLanguages types.Set    `tfsdk:"alternate_languages"`
	PageTranslation    types.Bool   `tfsdk:"page_translation"`
	DefaultLanguage    types.Int64  `tfsdk:"default_language"`
}

// Metadata sets the resource type name.
func (r *SiteMultilingualResource) Metadata(_ context.Context, req resource.MetadataRequest, resp *resource.MetadataResponse) {
	resp.TypeName = req.ProviderTypeName + "_site_multilingual"
}

// Schema defines the resource's Terraform schema.
func (r *SiteMultilingualResource) Schema(_ context.Context, _ resource.SchemaRequest, resp *resource.SchemaResponse) {
	resp.Schema = schema.Schema{
		Description: "Manages a site's multilingual user interface: whether it is on, the exact set of alternate languages users can " +
			"switch the site to, and whether pages and news can be translated. Attributes left unset are only recorded. Destroying the " +
			"resource leaves the settings as they are.",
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
			"enabled": schema.BoolAttribute{
				Optional:      true,
				Computed:      true,
				Description:   "Whether the multilingual user interface is on.",
				PlanModifiers: []planmodifier.Bool{boolplanmodifier.UseStateForUnknown()},
			},
			"alternate_languages": schema.SetAttribute{
				Optional:    true,
				Computed:    true,
				ElementType: types.Int64Type,
				Description: "Exact set of alternate languages (LCIDs), e.g. [1031, 1036, 1040]. Languages not listed are removed. The site's " +
					"default language is always available and doesn't belong in this set. New sites start with every language.",
				PlanModifiers: []planmodifier.Set{setplanmodifier.UseStateForUnknown()},
			},
			"page_translation": schema.BoolAttribute{
				Optional:      true,
				Computed:      true,
				Description:   "Whether pages and news can be translated into the alternate languages (the MultilingualPages feature).",
				PlanModifiers: []planmodifier.Bool{boolplanmodifier.UseStateForUnknown()},
			},
			"default_language": schema.Int64Attribute{
				Computed:    true,
				Description: "The site's default language (LCID), which is set when the site is created.",
			},
		},
	}
}

// Configure receives the shared *m365.Runner from the provider.
func (r *SiteMultilingualResource) Configure(_ context.Context, req resource.ConfigureRequest, resp *resource.ConfigureResponse) {
	r.runner = runnerFromProviderData(req.ProviderData, &resp.Diagnostics)
}

// Create applies the configured settings.
func (r *SiteMultilingualResource) Create(ctx context.Context, req resource.CreateRequest, resp *resource.CreateResponse) {
	var plan SiteMultilingualModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	if resp.Diagnostics.HasError() {
		return
	}
	resp.Diagnostics.Append(r.apply(ctx, &plan)...)
	if resp.Diagnostics.HasError() {
		return
	}
	plan.ID = plan.WebURL
	resp.Diagnostics.Append(r.read(ctx, &plan)...)
	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// Read records the site's current settings.
func (r *SiteMultilingualResource) Read(ctx context.Context, req resource.ReadRequest, resp *resource.ReadResponse) {
	var state SiteMultilingualModel
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}
	diags := r.read(ctx, &state)
	if diags.HasError() {
		if _, err := r.fetchWeb(ctx, state.WebURL.ValueString()); m365.IsNotFound(err) {
			resp.State.RemoveResource(ctx)
			return
		}
	}
	resp.Diagnostics.Append(diags...)
	resp.Diagnostics.Append(resp.State.Set(ctx, state)...)
}

// Update applies the changed settings.
func (r *SiteMultilingualResource) Update(ctx context.Context, req resource.UpdateRequest, resp *resource.UpdateResponse) {
	var plan, state SiteMultilingualModel
	resp.Diagnostics.Append(req.Plan.Get(ctx, &plan)...)
	resp.Diagnostics.Append(req.State.Get(ctx, &state)...)
	if resp.Diagnostics.HasError() {
		return
	}
	resp.Diagnostics.Append(r.apply(ctx, &plan)...)
	if resp.Diagnostics.HasError() {
		return
	}
	plan.ID = state.ID
	resp.Diagnostics.Append(r.read(ctx, &plan)...)
	resp.Diagnostics.Append(resp.State.Set(ctx, plan)...)
}

// Delete leaves the site's settings as they are.
func (r *SiteMultilingualResource) Delete(_ context.Context, _ resource.DeleteRequest, _ *resource.DeleteResponse) {
}

// ImportState imports by the web URL.
func (r *SiteMultilingualResource) ImportState(ctx context.Context, req resource.ImportStateRequest, resp *resource.ImportStateResponse) {
	webURL, err := siteURLFromImportID(req.ID)
	if err != nil {
		resp.Diagnostics.AddError("Invalid import ID", err.Error())
		return
	}
	resp.Diagnostics.Append(resp.State.SetAttribute(ctx, path.Root("id"), webURL)...)
	resp.Diagnostics.Append(resp.State.SetAttribute(ctx, path.Root("web_url"), webURL)...)
	resp.Diagnostics.Append(resp.State.SetAttribute(ctx, path.Root("alternate_languages"), types.SetValueMust(types.Int64Type, nil))...)
}

type multilingualWebResponse struct {
	IsMultilingual         bool    `json:"IsMultilingual"`
	Language               int64   `json:"Language"`
	SupportedUILanguageIds []int64 `json:"SupportedUILanguageIds"`
}

func (r *SiteMultilingualResource) fetchWeb(ctx context.Context, webURL string) (*multilingualWebResponse, error) {
	out, err := r.runner.Request(ctx, "get",
		strings.TrimRight(webURL, "/")+"/_api/web?$select=IsMultilingual,Language,SupportedUILanguageIds", nil, nil)
	if err != nil {
		return nil, err
	}
	var web multilingualWebResponse
	if err := json.Unmarshal(out, &web); err != nil {
		return nil, fmt.Errorf("parsing web: %w\nJSON: %s", err, out)
	}
	return &web, nil
}

// apply changes what is configured and differs from the site, with one CSOM
// request for the web settings and the CLI for the feature.
func (r *SiteMultilingualResource) apply(ctx context.Context, plan *SiteMultilingualModel) (diags diag.Diagnostics) {
	webURL := plan.WebURL.ValueString()
	web, err := r.fetchWeb(ctx, webURL)
	if err != nil {
		diags.AddError("Failed to read web", err.Error())
		return diags
	}

	var actions strings.Builder
	id := 10
	if !plan.Enabled.IsNull() && !plan.Enabled.IsUnknown() && plan.Enabled.ValueBool() != web.IsMultilingual {
		fmt.Fprintf(&actions, `<SetProperty Id="%d" ObjectPathId="2" Name="IsMultilingual"><Parameter Type="Boolean">%t</Parameter></SetProperty>`, id, plan.Enabled.ValueBool())
		id++
	}
	if !plan.AlternateLanguages.IsNull() && !plan.AlternateLanguages.IsUnknown() {
		var want []int64
		diags.Append(plan.AlternateLanguages.ElementsAs(ctx, &want, false)...)
		if diags.HasError() {
			return diags
		}
		for _, l := range want {
			if l == web.Language {
				diags.AddAttributeError(path.Root("alternate_languages"), "Default language in alternate_languages",
					fmt.Sprintf("%d is the site's default language, which is always available. Remove it from alternate_languages.", l))
				return diags
			}
		}
		add, remove := diffLanguages(alternateLanguages(web), want, web.Language)
		for _, lcid := range add {
			fmt.Fprintf(&actions, `<Method Name="AddSupportedUILanguage" Id="%d" ObjectPathId="2"><Parameters><Parameter Type="Int32">%d</Parameter></Parameters></Method>`, id, lcid)
			id++
		}
		for _, lcid := range remove {
			fmt.Fprintf(&actions, `<Method Name="RemoveSupportedUILanguage" Id="%d" ObjectPathId="2"><Parameters><Parameter Type="Int32">%d</Parameter></Parameters></Method>`, id, lcid)
			id++
		}
	}
	if actions.Len() > 0 {
		fmt.Fprintf(&actions, `<Method Name="Update" Id="%d" ObjectPathId="2" />`, id)
		if _, err := csomProcessQuery(ctx, r.runner, webURL, actions.String(), csomWebPaths); err != nil {
			diags.AddError("Failed to update multilingual settings", err.Error())
			return diags
		}
	}

	if !plan.PageTranslation.IsNull() && !plan.PageTranslation.IsUnknown() {
		active, err := webFeatureActive(ctx, r.runner, webURL, multilingualPagesFeature)
		if err != nil {
			diags.AddError("Failed to read web features", err.Error())
			return diags
		}
		if want := plan.PageTranslation.ValueBool(); want != active {
			verb := "enable"
			args := []string{"spo", "feature", verb, "--webUrl", webURL, "--id", multilingualPagesFeature, "--scope", "Web"}
			if !want {
				args[2] = "disable"
				args = append(args, "--force")
			}
			if err := r.runner.Exec(ctx, args...); err != nil {
				diags.AddError("Failed to change page translation", err.Error())
			}
		}
	}
	return diags
}

// read records the site's settings into model.
func (r *SiteMultilingualResource) read(ctx context.Context, model *SiteMultilingualModel) (diags diag.Diagnostics) {
	webURL := model.WebURL.ValueString()
	web, err := r.fetchWeb(ctx, webURL)
	if err != nil {
		diags.AddError("Failed to read web", err.Error())
		return diags
	}
	active, err := webFeatureActive(ctx, r.runner, webURL, multilingualPagesFeature)
	if err != nil {
		diags.AddError("Failed to read web features", err.Error())
		return diags
	}
	langs, d := types.SetValueFrom(ctx, types.Int64Type, alternateLanguages(web))
	diags.Append(d...)
	model.Enabled = types.BoolValue(web.IsMultilingual)
	model.AlternateLanguages = langs
	model.PageTranslation = types.BoolValue(active)
	model.DefaultLanguage = types.Int64Value(web.Language)
	return diags
}

// alternateLanguages returns the web's supported languages except its default.
func alternateLanguages(web *multilingualWebResponse) []int64 {
	langs := []int64{}
	for _, l := range web.SupportedUILanguageIds {
		if l != web.Language {
			langs = append(langs, l)
		}
	}
	sort.Slice(langs, func(i, j int) bool { return langs[i] < langs[j] })
	return langs
}

// diffLanguages returns the languages to add and to remove. The default
// language is never removed, nor added, since it is always supported.
func diffLanguages(current, want []int64, defaultLanguage int64) (add, remove []int64) {
	have := map[int64]bool{}
	for _, l := range current {
		have[l] = true
	}
	wanted := map[int64]bool{}
	for _, l := range want {
		wanted[l] = true
		if !have[l] && l != defaultLanguage {
			add = append(add, l)
		}
	}
	for _, l := range current {
		if !wanted[l] && l != defaultLanguage {
			remove = append(remove, l)
		}
	}
	sort.Slice(add, func(i, j int) bool { return add[i] < add[j] })
	sort.Slice(remove, func(i, j int) bool { return remove[i] < remove[j] })
	return add, remove
}

// webFeatureActive reports whether a web-scoped feature is active.
func webFeatureActive(ctx context.Context, runner *m365.Runner, webURL, featureID string) (bool, error) {
	out, err := runner.Run(ctx, "spo", "feature", "list", "--webUrl", webURL, "--scope", "Web")
	if err != nil {
		return false, err
	}
	var features []struct {
		DefinitionId string `json:"DefinitionId"`
	}
	if err := json.Unmarshal(out, &features); err != nil {
		return false, fmt.Errorf("parsing features: %w\nJSON: %s", err, out)
	}
	for _, f := range features {
		if strings.EqualFold(m365.NormalizeGUID(f.DefinitionId), featureID) {
			return true, nil
		}
	}
	return false, nil
}

package sharepoint

import (
	"fmt"

	"github.com/fabianhutzli/terraform-provider-sharepoint/internal/m365"
	"github.com/hashicorp/terraform-plugin-framework/diag"
)

// runnerFromProviderData returns the *m365.Runner the provider passes to its
// resources and data sources, or nil before the provider is configured.
func runnerFromProviderData(data any, diags *diag.Diagnostics) *m365.Runner {
	if data == nil {
		return nil
	}
	runner, ok := data.(*m365.Runner)
	if !ok {
		diags.AddError("Unexpected provider data type", fmt.Sprintf("expected *m365.Runner, got %T", data))
		return nil
	}
	return runner
}

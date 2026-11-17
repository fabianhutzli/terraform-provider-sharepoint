package sharepoint

import (
	"context"
	"time"

	"github.com/hashicorp/terraform-plugin-framework-timeouts/resource/timeouts"
	"github.com/hashicorp/terraform-plugin-framework/attr"
	"github.com/hashicorp/terraform-plugin-framework/types"
)

const (
	// defaultSiteCreateTimeout bounds creating a site: SharePoint provisions
	// it in the background, and joining a hub or registering one can only
	// start once that has finished.
	defaultSiteCreateTimeout = 10 * time.Minute
	// defaultDesignApplyTimeout bounds running a site design's scripts,
	// which SharePoint does one action after another.
	defaultDesignApplyTimeout = 20 * time.Minute
)

// nullTimeouts returns an unset timeouts block with the given operations,
// for state that doesn't come from a plan, such as an import.
func nullTimeouts(operations ...string) timeouts.Value {
	attrTypes := map[string]attr.Type{}
	for _, op := range operations {
		attrTypes[op] = types.StringType
	}
	return timeouts.Value{Object: types.ObjectNull(attrTypes)}
}

// waitDeadline returns when a polling loop must give up: the context's
// deadline, which comes from the resource's timeouts, or fallback from now
// if the context has none.
func waitDeadline(ctx context.Context, fallback time.Duration) time.Time {
	if deadline, ok := ctx.Deadline(); ok {
		return deadline
	}
	return time.Now().Add(fallback)
}

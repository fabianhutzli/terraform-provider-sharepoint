package sharepoint

import (
	"fmt"
	"sort"
	"strconv"
)

// permissionKinds maps SharePoint permission names to their PermissionKind
// value, as in the m365 CLI's base-permissions.js (and SharePoint's own
// Microsoft.SharePoint.Client.PermissionKind). EmptyMask and FullMask are
// left out: they aren't single permissions.
var permissionKinds = map[string]uint{
	"ViewListItems":                 1,
	"AddListItems":                  2,
	"EditListItems":                 3,
	"DeleteListItems":               4,
	"ApproveItems":                  5,
	"OpenItems":                     6,
	"ViewVersions":                  7,
	"DeleteVersions":                8,
	"CancelCheckout":                9,
	"ManagePersonalViews":           10,
	"ManageLists":                   12,
	"ViewFormPages":                 13,
	"AnonymousSearchAccessList":     14,
	"Open":                          17,
	"ViewPages":                     18,
	"AddAndCustomizePages":          19,
	"ApplyThemeAndBorder":           20,
	"ApplyStyleSheets":              21,
	"ViewUsageData":                 22,
	"CreateSSCSite":                 23,
	"ManageSubwebs":                 24,
	"CreateGroups":                  25,
	"ManagePermissions":             26,
	"BrowseDirectories":             27,
	"BrowseUserInfo":                28,
	"AddDelPrivateWebParts":         29,
	"UpdatePersonalWebParts":        30,
	"ManageWeb":                     31,
	"AnonymousSearchAccessWebLists": 32,
	"UseClientIntegration":          37,
	"UseRemoteAPIs":                 38,
	"ManageAlerts":                  39,
	"CreateAlerts":                  40,
	"EditMyUserInfo":                41,
	"EnumeratePermissions":          63,
}

// permissionKindNames returns the permission names, sorted, for validators
// and error messages.
func permissionKindNames() []string {
	names := make([]string, 0, len(permissionKinds))
	for name := range permissionKinds {
		names = append(names, name)
	}
	sort.Strings(names)
	return names
}

// basePermissionsMask returns the High and Low halves of the BasePermissions
// bitmask for a set of permission names, as decimal strings, which is how
// SharePoint's REST API takes them. Permission kind k sets bit k-1.
func basePermissionsMask(names []string) (high, low string, err error) {
	var mask uint64
	for _, name := range names {
		kind, ok := permissionKinds[name]
		if !ok {
			return "", "", fmt.Errorf("unknown permission %q", name)
		}
		mask |= 1 << (kind - 1)
	}
	return strconv.FormatUint(mask>>32, 10), strconv.FormatUint(mask&0xFFFFFFFF, 10), nil
}

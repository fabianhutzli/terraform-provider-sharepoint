package sharepoint

import "testing"

func TestBasePermissionsMask(t *testing.T) {
	tests := []struct {
		name      string
		perms     []string
		high, low string
	}{
		{name: "empty", perms: nil, high: "0", low: "0"},
		{name: "first bit", perms: []string{"ViewListItems"}, high: "0", low: "1"},
		// SharePoint's built-in Read level: Low 138612833, High 176.
		{name: "read", perms: []string{
			"ViewListItems", "OpenItems", "ViewVersions", "ViewFormPages", "Open", "ViewPages",
			"CreateSSCSite", "BrowseUserInfo", "UseClientIntegration", "UseRemoteAPIs", "CreateAlerts",
		}, high: "176", low: "138612833"},
		{name: "last low bit", perms: []string{"AnonymousSearchAccessWebLists"}, high: "0", low: "2147483648"},
		{name: "enumerate permissions", perms: []string{"EnumeratePermissions"}, high: "1073741824", low: "0"},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			high, low, err := basePermissionsMask(tt.perms)
			if err != nil || high != tt.high || low != tt.low {
				t.Errorf("basePermissionsMask() = %s, %s, %v, want %s, %s", high, low, err, tt.high, tt.low)
			}
		})
	}
	if _, _, err := basePermissionsMask([]string{"Bogus"}); err == nil {
		t.Error("basePermissionsMask(Bogus) didn't fail")
	}
}

package sharepoint

import (
	"reflect"
	"testing"
)

func TestEntraGroupIDFromLogin(t *testing.T) {
	tests := []struct {
		login  string
		want   string
		wantOK bool
	}{
		{"c:0t.c|tenant|7C1E4B2A-3D5F-4A6B-9C8D-0E1F2A3B4C5D", "7c1e4b2a-3d5f-4a6b-9c8d-0e1f2a3b4c5d", true},
		{"c:0o.c|federateddirectoryclaimprovider|7c1e4b2a-3d5f-4a6b-9c8d-0e1f2a3b4c5d", "7c1e4b2a-3d5f-4a6b-9c8d-0e1f2a3b4c5d", true},
		// A group-connected site's owners claim isn't the group itself.
		{"c:0o.c|federateddirectoryclaimprovider|7c1e4b2a-3d5f-4a6b-9c8d-0e1f2a3b4c5d_o", "", false},
		{"i:0#.f|membership|admin@contoso.com", "", false},
		{"TF Import Test Owners", "", false},
	}
	for _, tt := range tests {
		got, ok := entraGroupIDFromLogin(tt.login)
		if got != tt.want || ok != tt.wantOK {
			t.Errorf("entraGroupIDFromLogin(%q) = %q, %v, want %q, %v", tt.login, got, ok, tt.want, tt.wantOK)
		}
	}
}

func TestPrincipalMatches(t *testing.T) {
	const user = "i:0#.f|membership|Admin@Contoso.com"
	const group = "c:0t.c|tenant|7c1e4b2a-3d5f-4a6b-9c8d-0e1f2a3b4c5d"
	if !principalMatches(user, "admin@contoso.com", "") {
		t.Error("user didn't match its UPN in another case")
	}
	if principalMatches(user, "other@contoso.com", "") {
		t.Error("user matched another UPN")
	}
	if !principalMatches(group, "", "7C1E4B2A-3D5F-4A6B-9C8D-0E1F2A3B4C5D") {
		t.Error("group didn't match its ID in upper case")
	}
	if principalMatches(group, "admin@contoso.com", "") {
		t.Error("group matched a UPN")
	}
}

func TestDiffIDs(t *testing.T) {
	add, remove := diffIDs([]string{"a", "b", "c"}, []string{"B", "c", "d"})
	if !reflect.DeepEqual(add, []string{"d"}) || !reflect.DeepEqual(remove, []string{"a"}) {
		t.Errorf("diffIDs = %v, %v, want [d], [a]", add, remove)
	}
	add, remove = diffIDs(nil, nil)
	if len(add) != 0 || len(remove) != 0 {
		t.Errorf("diffIDs(nil, nil) = %v, %v", add, remove)
	}
}

func TestKeepCase(t *testing.T) {
	got := keepCase([]string{"abc", "def"}, []string{"ABC"})
	if !reflect.DeepEqual(got, []string{"ABC", "def"}) {
		t.Errorf("keepCase = %v", got)
	}
}

func TestPickRoleDefinition(t *testing.T) {
	defs := []roleDefinitionWithHidden{
		{roleDefinitionResponse: roleDefinitionResponse{Id: 1, Name: "Lesen", RoleTypeKind: 2}},
		{roleDefinitionResponse: roleDefinitionResponse{Id: 2, Name: "TF Reviewer", RoleTypeKind: 0}},
	}
	if d, err := pickRoleDefinition(defs, "", "Reader"); err != nil || d.Id != 1 {
		t.Errorf("by role type: %v, %v", d, err)
	}
	if d, err := pickRoleDefinition(defs, "TF Reviewer", ""); err != nil || d.Id != 2 {
		t.Errorf("by name: %v, %v", d, err)
	}
	if _, err := pickRoleDefinition(defs, "", "Editor"); err == nil {
		t.Error("missing role type didn't fail")
	}
	// A custom level has RoleTypeKind None and must not match a role_type lookup.
	if _, err := pickRoleDefinition(defs, "", "None"); err == nil {
		t.Error("role_type None matched a custom level")
	}
}

func TestJoinQuoted(t *testing.T) {
	if got := joinQuoted([]string{"a", "b", "c"}); got != `"a", "b" or "c"` {
		t.Errorf("joinQuoted = %s", got)
	}
}

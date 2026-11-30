package sharepoint

import "testing"

func TestGroupNamesHaveTitle(t *testing.T) {
	tests := []struct {
		title string
		names []string
		want  bool
	}{
		{"TF Phase Test Site", []string{"Besitzer von TF Phase Test Site", "Mitglieder von TF Phase Test Site", "Besucher von TF Phase Test Site"}, true},
		{"HR", []string{"HR Owners", "HR Members", "HR Visitors"}, true},
		{"TF Phase Test Site", []string{"Besitzer von Website", "Mitglieder von Website", "Besucher von Website"}, false},
		{"TF Phase Test Site", []string{"Besitzer von TF Phase Test Site", "Mitglieder von Website", "Besucher von Website"}, false},
		{"", []string{"Owners"}, false},
	}
	for _, tt := range tests {
		if got := groupNamesHaveTitle(tt.title, tt.names); got != tt.want {
			t.Errorf("groupNamesHaveTitle(%q, %q) = %v, want %v", tt.title, tt.names, got, tt.want)
		}
	}
}

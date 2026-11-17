package sharepoint

import (
	"reflect"
	"testing"
)

func TestAlternateLanguages(t *testing.T) {
	web := &multilingualWebResponse{Language: 1031, SupportedUILanguageIds: []int64{1036, 1031, 1033, 1040}}
	if got := alternateLanguages(web); !reflect.DeepEqual(got, []int64{1033, 1036, 1040}) {
		t.Errorf("alternateLanguages = %v", got)
	}
	if got := alternateLanguages(&multilingualWebResponse{Language: 1033}); len(got) != 0 || got == nil {
		t.Errorf("alternateLanguages of a site with none = %#v, want an empty slice", got)
	}
}

func TestDiffLanguages(t *testing.T) {
	add, remove := diffLanguages([]int64{1036, 2108, 1049}, []int64{1036, 1040}, 1031)
	if !reflect.DeepEqual(add, []int64{1040}) || !reflect.DeepEqual(remove, []int64{1049, 2108}) {
		t.Errorf("diffLanguages = %v, %v", add, remove)
	}
	// The default language is never added or removed.
	add, remove = diffLanguages([]int64{1036}, []int64{1031}, 1031)
	if len(add) != 0 || !reflect.DeepEqual(remove, []int64{1036}) {
		t.Errorf("diffLanguages with the default = %v, %v", add, remove)
	}
}

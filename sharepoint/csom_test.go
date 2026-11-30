package sharepoint

import "testing"

func TestParseCSOMResponse(t *testing.T) {
	parts, err := parseCSOMResponse([]byte(`[{"SchemaVersion":"15.0.0.0","ErrorInfo":null},7,{"IsNull":false}]`))
	if err != nil || len(parts) != 2 {
		t.Fatalf("parts = %v, err = %v", parts, err)
	}
	_, err = parseCSOMResponse([]byte(`[{"ErrorInfo":{"ErrorMessage":"Access denied.","ErrorTypeName":"System.UnauthorizedAccessException"}}]`))
	if err == nil || err.Error() != "Access denied. (System.UnauthorizedAccessException)" {
		t.Errorf("err = %v", err)
	}
	if _, err := parseCSOMResponse([]byte(`{}`)); err == nil {
		t.Error("an object response didn't fail")
	}
}

func TestXMLText(t *testing.T) {
	if got := xmlText(`a<b>&"c"`); got != "a&lt;b&gt;&amp;&#34;c&#34;" {
		t.Errorf("xmlText = %s", got)
	}
}

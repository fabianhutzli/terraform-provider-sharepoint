# The built-in Read level, named "Lesen" on a German site.
data "sharepoint_role_definition" "read" {
  site_url  = "https://contoso.sharepoint.com/sites/hr"
  role_type = "Reader"
}

# A custom level, by name.
data "sharepoint_role_definition" "reviewer" {
  site_url = "https://contoso.sharepoint.com/sites/hr"
  name     = "Reviewer"
}

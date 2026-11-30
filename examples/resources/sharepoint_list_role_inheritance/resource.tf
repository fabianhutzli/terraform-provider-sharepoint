resource "sharepoint_list" "contracts" {
  web_url       = "https://contoso.sharepoint.com/sites/hr"
  title         = "Contracts"
  base_template = "DocumentLibrary"
}

# The library starts with a copy of the site's permissions.
resource "sharepoint_list_role_inheritance" "contracts" {
  web_url = sharepoint_list.contracts.web_url
  list_id = sharepoint_list.contracts.id
}

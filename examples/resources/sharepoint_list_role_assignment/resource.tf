data "sharepoint_site_associated_groups" "hr" {
  site_url = "https://contoso.sharepoint.com/sites/hr"
}

data "sharepoint_role_definition" "read" {
  site_url  = "https://contoso.sharepoint.com/sites/hr"
  role_type = "Reader"
}

# Visitors can read the library.
resource "sharepoint_list_role_assignment" "contracts_visitors" {
  web_url            = sharepoint_list_role_inheritance.contracts.web_url
  list_id            = sharepoint_list_role_inheritance.contracts.list_id
  group_id           = data.sharepoint_site_associated_groups.hr.visitors_group_id
  role_definition_id = data.sharepoint_role_definition.read.id
}

# An Entra group can contribute.
resource "sharepoint_list_role_assignment" "contracts_legal" {
  web_url              = sharepoint_list_role_inheritance.contracts.web_url
  list_id              = sharepoint_list_role_inheritance.contracts.list_id
  entra_group_id       = "11111111-1111-1111-1111-111111111111"
  role_definition_name = "Contribute"
}

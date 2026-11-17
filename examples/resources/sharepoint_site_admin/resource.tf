resource "sharepoint_site_admin" "it_admins" {
  site_url       = "https://contoso.sharepoint.com/sites/hr"
  entra_group_id = "11111111-1111-1111-1111-111111111111"
}

resource "sharepoint_site_admin" "deputy" {
  site_url            = "https://contoso.sharepoint.com/sites/hr"
  user_principal_name = "deputy@contoso.com"
}

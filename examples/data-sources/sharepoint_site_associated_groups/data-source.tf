data "sharepoint_site_associated_groups" "hr" {
  site_url = "https://contoso.sharepoint.com/sites/hr"
}

# The Visitors group's ID, whatever the site's title or language.
resource "sharepoint_site_group_entra_members" "hr_visitors" {
  site_url        = data.sharepoint_site_associated_groups.hr.site_url
  group_id        = data.sharepoint_site_associated_groups.hr.visitors_group_id
  entra_group_ids = ["11111111-1111-1111-1111-111111111111"]
}

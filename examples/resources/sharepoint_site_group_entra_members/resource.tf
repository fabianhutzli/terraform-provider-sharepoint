data "sharepoint_site_associated_groups" "hr" {
  site_url = "https://contoso.sharepoint.com/sites/hr"
}

# Exactly these Entra groups are members of HR Members. Other Entra groups are
# removed; individual users stay.
resource "sharepoint_site_group_entra_members" "hr_members" {
  site_url = data.sharepoint_site_associated_groups.hr.site_url
  group_id = data.sharepoint_site_associated_groups.hr.members_group_id
  entra_group_ids = [
    "11111111-1111-1111-1111-111111111111",
    "22222222-2222-2222-2222-222222222222",
  ]
}

# Import ID format: <site_url>|<group_id>
# Find the group ID with `m365 spo group list --webUrl <site_url>`, or with the
# sharepoint_site_associated_groups data source.
terraform import sharepoint_site_group_entra_members.hr_members "https://contoso.sharepoint.com/sites/hr|5"

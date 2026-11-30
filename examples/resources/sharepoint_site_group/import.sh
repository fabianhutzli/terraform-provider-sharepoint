# Import ID format: <site_url>|<group_id>
# Find the ID with `m365 spo group list --webUrl <site_url>`.
# A group holding more than one permission level can't be imported.
#
# Name, description and permission_level are updated in place, so a mismatch
# only shows as a change, never as a replacement.
terraform import sharepoint_site_group.hr_editors "https://contoso.sharepoint.com/sites/hr|12"

# Import ID format: <site_url>|<role_definition_id>
# Find the ID with `m365 spo roledefinition list --webUrl <site_url>`.
# Only custom permission levels can be imported, not built-in ones such as Read.
#
# Name, description and base_permissions are updated in place, so a mismatch
# only shows as a change, never as a replacement.
terraform import sharepoint_permission_level.contribute_no_delete "https://contoso.sharepoint.com/sites/hr|1073741835"

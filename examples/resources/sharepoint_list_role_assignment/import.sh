# Import ID format: <web_url>|<list_id>|<principal_id>|<role_definition_id>
# principal_id is the principal's numeric ID on the site: a site group's ID,
# or the site user ID of an Entra group or user.
terraform import sharepoint_list_role_assignment.contracts_visitors "https://contoso.sharepoint.com/sites/hr|3f2b6b5e-0c1d-4a7e-9d8f-1a2b3c4d5e6f|4|1073741826"

# Import ID format: <site_url>|<site_design_id>
#
# Importing adopts a design that was already applied to the site, and applies
# nothing. The first content_version the configuration sets afterwards is only
# recorded; the design is applied again when content_version or
# site_design_id changes after that.
terraform import sharepoint_site_design_apply.hr "https://contoso.sharepoint.com/sites/hr|9a8b7c6d-5e4f-4a3b-8c2d-1e0f9a8b7c6d"

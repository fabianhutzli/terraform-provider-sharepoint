# Import ID format: <site_script_id>
# Find the ID with `m365 spo sitescript list`.
#
# content is recorded as SharePoint holds it. A script uploaded as text, as
# PnP PowerShell does, plans no change against the same file. One uploaded by
# the m365 CLI or this provider is stored minified, so the first plan shows a
# whitespace-only change of content; applying it only records your text.
terraform import sharepoint_site_script.department "4d3c2b1a-0f9e-4d8c-a7b6-5e4f3d2c1b0a"

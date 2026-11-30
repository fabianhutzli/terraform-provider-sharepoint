# Users can switch the site to German, French or Italian, and pages can be
# translated into those languages.
resource "sharepoint_site_multilingual" "hr" {
  web_url             = "https://contoso.sharepoint.com/sites/hr"
  enabled             = true
  alternate_languages = [1031, 1036, 1040]
  page_translation    = true
}

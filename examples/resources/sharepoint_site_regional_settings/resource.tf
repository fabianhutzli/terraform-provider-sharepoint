# A German-language site in Switzerland: Swiss date and number formats and
# the Bern time zone.
resource "sharepoint_site_regional_settings" "hr" {
  web_url      = "https://contoso.sharepoint.com/sites/hr"
  locale_id    = 2055
  time_zone_id = 4
}

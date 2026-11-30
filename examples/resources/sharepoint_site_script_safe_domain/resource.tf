resource "sharepoint_site_script_safe_domain" "media" {
  site_url = "https://contoso.sharepoint.com/sites/hr"
  domain   = "media.contoso.com"
}

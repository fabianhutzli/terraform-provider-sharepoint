data "sharepoint_hub_site" "intranet" {
  url = "https://contoso.sharepoint.com/sites/intranet"
}

output "intranet_hub_id" {
  value = data.sharepoint_hub_site.intranet.hub_site_id
}

# Changelog

All notable changes to this project are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/).

## [Unreleased]

### Added

- `sharepoint_site`, `sharepoint_associated_site`, `sharepoint_hub_site`: a `timeouts` block with `create` (default 10 minutes), which bounds waiting for a new site to finish provisioning. `sharepoint_site_design_apply`: `create` and `update` (default 20 minutes). The waits used to be fixed at 3 minutes for provisioning and 2 for joining or registering a hub.

### Fixed

- Terraform runs on the same machine at the same time no longer fail with "CachePersistenceError: Verifing persistence failed". Version 12 of the CLI checks the operating system's credential store when it starts, and two processes doing that at once make one fail. The check comes before the CLI sends any request, so the provider runs the command again.
- A command stopped by a timeout now says which command it was and that it ran out of time, instead of "signal: killed".

### Security

- The provider signs the m365 CLI in with a session of its own, in a private temporary directory that it removes when Terraform stops it. The CLI keeps the certificate, its password and access tokens in its session files, which used to stay in the user's home directory after Terraform finished. Set `SHAREPOINT_M365_SHARED_SESSION=true` to use the CLI session in the home directory as before.

## [0.3.0] - 2026-11-30

### Changed

- **Breaking:** the provider now needs version 12 or later of the m365 CLI (`npm install -g @pnp/cli-microsoft365@12`). It checks the version when it first signs in and stops with an error naming the installed version if it is older. Version 12 changed options and output the provider relies on.
- `sharepoint_navigation_node`: `is_external` is deprecated and ignored, because version 12 of the CLI removed the option. SharePoint decides from the URL whether a link is external. Remove the attribute from your configuration.
- `importgen` no longer writes `is_external` for navigation nodes.
- `sharepoint_permission_level`: changing `name`, `description` or `base_permissions` updates the permission level in place instead of replacing it, so groups and users that hold it keep their assignments. Unknown permission names in `base_permissions` are rejected at plan time; they used to be ignored silently.
- `sharepoint_site_group`: `permission_level` is now read from the site on every refresh, so a level changed outside Terraform shows up in the plan. Changing it, or `name`, updates the group in place instead of replacing it.
- `sharepoint_hub_site`: changing `lcid` now replaces the site, like `sharepoint_site` and `sharepoint_associated_site`. It used to be ignored without a warning, because SharePoint can't change a site's language.
- `sharepoint_site_script`: `content_hash` is known at plan time, so a `sharepoint_site_design_apply` that uses it as `content_version` only plans a change when the script's content changes in meaning.

### Added

- Data sources `sharepoint_site_associated_groups` (a site's Owners, Members and Visitors groups), `sharepoint_role_definition` (a permission level by name or built-in role type, independent of the site's language) and `sharepoint_hub_site` (a hub's IDs and settings, including the site design it applies).
- `sharepoint_site_admin`: makes a user or Entra group an additional site collection administrator, leaving the other administrators alone.
- `sharepoint_site_group_entra_members`: sets the exact Entra groups in a site group and removes others, while individual users stay.
- `sharepoint_list_role_inheritance` and `sharepoint_list_role_assignment`: give a list its own permissions and grant permission levels on it. Destroying an assignment removes only that one permission level.
- `sharepoint_site_regional_settings`: sets a site's locale and time zone at any time, not only when the site is created.
- `sharepoint_site_multilingual`: turns the multilingual user interface on or off, sets the exact alternate languages, and turns page translation on or off.
- `sharepoint_site_script_safe_domain`: allows contributors to embed content from a domain (HTML Field Security). Works on sites that don't allow custom script. On a site that is still being set up, SharePoint can reject or lose a new domain, so the provider adds it again until it stays, for up to 2 minutes.
- `sharepoint_hub_site`: `site_design_id`, the site design SharePoint applies to every site that joins the hub.
- `sharepoint_site_group`: `owner_group_id`, to make another site group, such as the site's Owners group, the group's owner.
- `sharepoint_site_script`, `sharepoint_site_design`: `version`, the version number SharePoint stores, which it only changes when it is set.
- `sharepoint_site_script`, `sharepoint_site_design` and `sharepoint_site_design_apply` can be imported. Importing a design application adopts it without applying the design again.

### Fixed

- `sharepoint_hub_site`: `requires_join_approval` is now applied to the hub and read back from it. It used to be recorded in state only. Left unset, the hub's current setting is recorded instead of being assumed false.
- `sharepoint_associated_site`: a site moved to another hub or disconnected outside Terraform now shows up as a change of `hub_site_url`, and the next apply moves it back. `hub_site_id` is updated after a move; it used to keep the old hub's ID.
- `sharepoint_site_script`: a description left unset in configuration no longer shows as changing whenever another attribute does.
- `sharepoint_navigation_node`: `open_in_new_window` is now read from SharePoint, so a change made outside Terraform shows up in the plan, and an imported node keeps its setting. `importgen` writes it for nodes that open in a new window.
- `sharepoint_navigation_node`: a URL that SharePoint returns with a trailing slash, such as a link to a list, no longer shows as a change.
- `sharepoint_site`, `sharepoint_associated_site` and `sharepoint_hub_site`: creating a site now also waits, for up to 2 minutes, until SharePoint has named its default groups after the site's title. For about half a minute after creation they carry a placeholder name, such as "Besitzer von Website", so a group member referring to the group by its name failed with "group not found", and `sharepoint_site_associated_groups` returned the placeholder names.
- Destroying a site together with its lists, views, fields, groups, group members, permissions or other settings no longer fails with errors such as "List does not exist." or "[object Object]" when the site or list is deleted first. That happened when the resources don't reference each other, as in configurations written by `importgen`, so Terraform deletes them all at once. A remove that fails now checks whether the object is still there, and only reports the error if it is.
- `sharepoint_site`, `sharepoint_associated_site`, `sharepoint_hub_site` and `sharepoint_list` still delete permanently, as before. Version 12 of the CLI would otherwise move a deleted list to the recycle bin, and it no longer accepts the option the provider used to delete a site permanently.

## [0.2.0] - 2026-11-16

### Added

- Provider: `auth_type` attribute (`SHAREPOINT_AUTH_TYPE`) to choose between `certificate` (the default, so existing configurations keep working unchanged), `identity` and `federatedIdentity` authentication.
- Provider: Azure managed identity authentication (`auth_type = "identity"`), system-assigned or user-assigned via `client_id`.
- Provider: workload identity federation from GitHub Actions or Azure DevOps (`auth_type = "federatedIdentity"`), with no stored secret.
- `sharepoint_site`, `sharepoint_associated_site` and `sharepoint_hub_site` can be imported, using the site's URL as the import ID. Importing needs SharePoint admin access, because it reads the site's admin properties. `site_design` can't be read back, so it is recorded as `Topic`.
- `sharepoint_permission_level` (custom levels only), `sharepoint_site_group`, `sharepoint_list`, `sharepoint_navigation_node` and `sharepoint_site_group_member` (Entra groups only) can be imported.
- `importgen` (`cmd/importgen`) writes import blocks and matching resource blocks for an existing site and its structure, so the first plan after importing shows no changes.
- `sharepoint_field` and `sharepoint_list_view` can be imported. On an imported field, `xml` and `options` are only recorded and never replace it, because SharePoint's version of the XML can't be matched in configuration.

### Fixed

- Resources deleted outside Terraform are now recognized on sites in any language, and missing fields, list views, permission levels and navigation nodes are recognized at all. Refresh used to fail with an error instead of removing them from state. This relies on the HTTP status and SharePoint error code rather than the translated message.
- `sharepoint_site_group`: with `permission_level` unset in config, changing `description` no longer plans a replacement of the group.
- `sharepoint_field` example: the list column now uses the `AddFieldInternalNameHint` option. Without it SharePoint named the column after its display name, so the `sharepoint_list_view` example's query referred to a column that didn't exist.
- `sharepoint_navigation_node`: updating a node with a server-relative `url` failed with "SharePoint URL is not available" unless a SharePoint address was set with `m365 spo set`.
- `sharepoint_navigation_node`: a percent-encoded `url` such as `Open%20requests.aspx` no longer fails with "Provider produced inconsistent result", since SharePoint stores it decoded.
- `sharepoint_navigation_node`: with `url` unset in config, changing another attribute no longer sends an empty URL.

### Changed

- `sharepoint_site`, `sharepoint_associated_site`: changing `title` now renames the site in place instead of replacing it.
- `sharepoint_site`, `sharepoint_associated_site`, `sharepoint_hub_site`: `owner` and `site_design` are only used when the site is created, and changing them no longer replaces the site.

### Security

- The certificate password is no longer passed to the `m365` CLI as a command-line argument, where other local users could see it in the process list. It is written to a temporary file readable only by the current user and passed by path.

## [0.1.0]

Initial release.

### Resources

- Sites: `sharepoint_site`, `sharepoint_hub_site`, `sharepoint_associated_site`
- Permissions: `sharepoint_permission_level`, `sharepoint_site_group`, `sharepoint_site_group_member`
- Site templates: `sharepoint_site_script`, `sharepoint_site_design`, `sharepoint_site_design_apply`
- SPFx: `sharepoint_app_catalog_app`, `sharepoint_spfx_solution_install`, `sharepoint_application_customizer`
- Lists: `sharepoint_list`, `sharepoint_list_view`, `sharepoint_field`
- Navigation and branding: `sharepoint_navigation_node`, `sharepoint_theme`, `sharepoint_theme_apply`
- Tenant: `sharepoint_tenant_settings`

### Notes

- All operations run through the [CLI for Microsoft 365](https://pnp.github.io/cli-microsoft365/) (`m365`), which must be installed on the machine running Terraform.
- Authentication is app-only, with an Entra ID app registration and a certificate.
- Every `m365` CLI invocation is serialized, because the CLI keeps its session in a single shared file (`~/.m365rc.json`).
- The certificate password is redacted from any `m365` CLI error output surfaced through Terraform diagnostics.

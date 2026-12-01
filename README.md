<p align="center">
  <a href="https://query.farm">
    <picture>
      <source media="(prefers-color-scheme: dark)" srcset="https://query.farm/media-kit/logo/wordmark-dark.svg">
      <img src="https://query.farm/media-kit/logo/wordmark-light.svg" alt="Query.Farm" width="300">
    </picture>
  </a>
</p>

<h1 align="center">vgi-azure-files</h1>

<p align="center">
  <a href="https://github.com/Query-farm/vgi-azure-files/actions/workflows/ci.yml"><img src="https://github.com/Query-farm/vgi-azure-files/actions/workflows/ci.yml/badge.svg?branch=main" alt="CI"></a>
  <a href="https://github.com/Query-farm/vgi-azure-files/releases/latest"><img src="https://img.shields.io/github/v/release/Query-farm/vgi-azure-files?sort=semver&color=45632F" alt="Latest release"></a>
  <a href="https://query.farm/products/orchard/connectors/azure-files/"><img src="https://img.shields.io/badge/docs-Orchard-D9A441" alt="Documentation on Orchard"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-blue" alt="License: MIT"></a>
  <a href="https://query.farm/vgi/"><img src="https://query.farm/media-kit/shields/vgi-worker.svg" alt="vgi worker: query.farm" height="20"></a>
</p>

<p align="center"><b>vgi-azure-files</b> · a <a href="https://query.farm/vgi/">VGI</a> worker by <a href="https://query.farm">Query.Farm</a></p>

A [VGI](https://query.farm) worker (**Microsoft 365 Content Delta**) for DuckDB. Microsoft 365 content as incremental (delta) DuckDB table functions over Microsoft Graph: `drive_items` (OneDrive / SharePoint document-library items, with an opt-in `_download_url` column) and `sharepoint_list_items` (SharePoint list items with their user-defined fields). Each scan returns the items created/updated or removed since the last cursor plus a single marker row (`_row_kind = 'marker'`) whose `_delta_next` holds the `@odata.deltaLink` to persist. Each call covers one drive or list; the caller keeps the `{resourceId -> deltaLink}` map. Call with no `delta_token` for a full sync. A credential-free `content_collections` view is also exposed.

<p align="center">
  <a href="https://query.farm/products/orchard/connectors/azure-files/">
    <picture>
      <source media="(prefers-color-scheme: dark)" srcset="https://query.farm/media-kit/products/orchard/orchard-banner-dark.png">
      <img src="https://query.farm/media-kit/products/orchard/orchard-banner-light.png" alt="Documentation and hosting on Orchard: every function and table with runnable examples; run it yourself or let Query.Farm host it" width="640">
    </picture>
  </a>
</p>

## Quick start

```sql
SET allow_extension_repositories = 'allowed';

CREATE EXTENSION REPOSITORY IF NOT EXISTS query_farm
    WITH PREFIX 'https://duckdb-extensions.query.farm';

INSTALL vgi FROM query_farm;
LOAD vgi FROM query_farm;

ATTACH 'azure' AS azure (
  TYPE vgi,
  LOCATION 'github-auto://Query-farm/vgi-azure-files'
);

-- Bind drive_items and expose its default result columns (credential-free;
-- the 'drive' placeholder satisfies onBind, LIMIT 0 skips the network.
-- Supply a real driveId and attach an azure_graph secret to sync).
SELECT id, name, size, web_url, last_modified_date_time
FROM azure.main.drive_items('placeholder-drive-id')
LIMIT 0;

-- Bind drive_items with include_download_url := true to expose the opt-in
-- _download_url capability column (credential-free; LIMIT 0 skips the
-- network).
SELECT id, name, _download_url
FROM azure.main.drive_items(
  'placeholder-drive-id',
  include_download_url := true
)
LIMIT 0;

-- Bind sharepoint_list_items and expose its result columns (credential-
-- free; the 'site'/'list' placeholders satisfy onBind, LIMIT 0 skips the
-- network. Supply real siteId/listId and attach an azure_graph secret to
-- sync).
SELECT id, name, web_url, last_modified_date_time
FROM azure.main.sharepoint_list_items(
  'placeholder-site-id',
  'placeholder-list-id'
)
LIMIT 0;
```

## Documentation

- **[Orchard: vgi-azure-files](https://query.farm/products/orchard/connectors/azure-files/)**: every function and table, with examples you can run, and setup for each way to run the worker (release binary, signed Docker image, or your own server).
- [Catalog reference](https://query.farm/products/orchard/connectors/azure-files/#catalog): the full list of functions and tables with their arguments and columns.
- [Executed notebooks](notebooks/README.md): worked analyses using the published worker.
- [What is VGI?](https://query.farm/vgi/): the protocol that connects workers like this one to DuckDB.

<p align="center">
  <a href="https://query.farm/vgi/"><img src="https://query.farm/media-kit/products/vgi/vgi-logo.png" alt="VGI: Vector Gateway Interface" width="160"></a>
</p>

## Development

```sh
make check   # everything CI runs: lint, unit tests, SQL tests, metadata lint
```

## License

MIT, see [LICENSE](LICENSE). Written by [Query.Farm](https://query.farm).

Copyright 2026 Query Farm LLC - https://query.farm

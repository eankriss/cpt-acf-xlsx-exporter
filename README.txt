CPT + ACF XLSX Exporter
=======================

Purpose
-------
Exports entries from a WordPress custom post type to an XLSX workbook while preserving UTF-8 / special characters.

Exported data
-------------
- Post ID
- Post Title
- Post Content (raw WordPress HTML)
- Custom taxonomies, one taxonomy per column
- ACF custom fields, one top-level ACF field per column

ACF arrays / complex fields
---------------------------
Repeater, flexible content, gallery, relationship, group, and other array/object values are serialized as readable JSON inside the XLSX cell.

Excel cell limit
----------------
Excel supports up to 32,767 characters in a cell. If a value exceeds that limit, this plugin automatically adds continuation columns, e.g.:
- Post Content
- Post Content (2)
- Post Content (3)

Requirements
------------
- WordPress 6.0+
- PHP 7.4+
- PHP ZipArchive extension
- Advanced Custom Fields (optional, but required for ACF field export)

Installation
------------
1. In WordPress Admin, go to Plugins > Add New > Upload Plugin.
2. Upload the ZIP file.
3. Activate "CPT + ACF XLSX Exporter".
4. Go to Tools > CPT XLSX Export.
5. Choose the custom post type.
6. Click Export XLSX.

Notes
-----
- The exporter includes publish, scheduled/future, draft, pending, and private posts.
- Built-in taxonomies such as Categories and Tags are intentionally excluded; only custom taxonomies are exported.
- The XLSX writer is bundled in the plugin and does not require Composer or PhpSpreadsheet.

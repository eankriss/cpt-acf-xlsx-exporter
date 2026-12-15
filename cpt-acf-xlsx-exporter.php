<?php
/**
 * Plugin Name: CPT + ACF XLSX Exporter
 * Description: Export custom post type entries to XLSX with Post ID, title, content, custom taxonomies, and ACF fields.
 * Version: 1.0.0
 * Author: OpenAI
 * Requires at least: 6.0
 * Requires PHP: 7.4
 * Text Domain: cpt-acf-xlsx-exporter
 */

if (!defined('ABSPATH')) {
    exit;
}

define('CPT_ACF_XLSX_EXPORTER_VERSION', '1.0.0');
define('CPT_ACF_XLSX_EXPORTER_PATH', plugin_dir_path(__FILE__));

require_once CPT_ACF_XLSX_EXPORTER_PATH . 'includes/class-simple-xlsx-writer.php';
require_once CPT_ACF_XLSX_EXPORTER_PATH . 'includes/class-cpt-acf-xlsx-exporter.php';

CPT_ACF_XLSX_Exporter::init();

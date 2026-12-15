<?php

if (!defined('ABSPATH')) {
    exit;
}

class CPT_ACF_XLSX_Exporter {
    const ACTION = 'cpt_acf_xlsx_export';
    const NONCE_ACTION = 'cpt_acf_xlsx_export_nonce';
    const CELL_LIMIT = 32767;
    const BATCH_SIZE = 200;

    public static function init() {
        add_action('admin_menu', array(__CLASS__, 'admin_menu'));
        add_action('admin_post_' . self::ACTION, array(__CLASS__, 'handle_export'));
    }

    public static function admin_menu() {
        add_management_page(
            'CPT + ACF XLSX Export',
            'CPT XLSX Export',
            'manage_options',
            'cpt-acf-xlsx-exporter',
            array(__CLASS__, 'render_page')
        );
    }

    public static function render_page() {
        if (!current_user_can('manage_options')) {
            return;
        }

        $post_types = self::get_custom_post_types();
        $acf_active = function_exists('get_fields');
        $zip_active = class_exists('ZipArchive');
        ?>
        <div class="wrap">
            <h1>CPT + ACF XLSX Exporter</h1>
            <p>Export a custom post type into an Excel <code>.xlsx</code> file.</p>

            <?php if (!$zip_active) : ?>
                <div class="notice notice-error"><p><strong>ZipArchive is not enabled.</strong> Enable the PHP ZIP extension before exporting XLSX files.</p></div>
            <?php endif; ?>

            <?php if (!$acf_active) : ?>
                <div class="notice notice-warning"><p>Advanced Custom Fields was not detected. Posts and custom taxonomies can still export, but ACF columns will be unavailable.</p></div>
            <?php endif; ?>

            <?php if (empty($post_types)) : ?>
                <div class="notice notice-warning"><p>No custom post types with an admin UI were found.</p></div>
            <?php else : ?>
                <form method="post" action="<?php echo esc_url(admin_url('admin-post.php')); ?>">
                    <input type="hidden" name="action" value="<?php echo esc_attr(self::ACTION); ?>">
                    <?php wp_nonce_field(self::NONCE_ACTION, '_cpt_acf_xlsx_nonce'); ?>

                    <table class="form-table" role="presentation">
                        <tr>
                            <th scope="row"><label for="post_type">Custom Post Type</label></th>
                            <td>
                                <select name="post_type" id="post_type" required>
                                    <?php foreach ($post_types as $post_type) : ?>
                                        <option value="<?php echo esc_attr($post_type->name); ?>">
                                            <?php echo esc_html($post_type->labels->singular_name . ' (' . $post_type->name . ')'); ?>
                                        </option>
                                    <?php endforeach; ?>
                                </select>
                            </td>
                        </tr>
                        <tr>
                            <th scope="row">ACF Values</th>
                            <td>
                                <label>
                                    <input type="checkbox" name="acf_formatted" value="1" checked>
                                    Use ACF formatted values
                                </label>
                                <p class="description">Recommended for image/file/select/relationship fields. Arrays and objects are exported as JSON.</p>
                            </td>
                        </tr>
                    </table>

                    <p>The export contains:</p>
                    <ul style="list-style:disc;padding-left:24px;">
                        <li>Post ID</li>
                        <li>Post Title</li>
                        <li>Post Content (raw WordPress HTML)</li>
                        <li>Each custom taxonomy in its own column</li>
                        <li>Each ACF field in its own column</li>
                    </ul>
                    <p class="description">If a value exceeds Excel's 32,767-character per-cell limit, it is continued into numbered columns so the content is not silently truncated.</p>

                    <?php submit_button('Export XLSX', 'primary', 'submit', false, $zip_active ? array() : array('disabled' => 'disabled')); ?>
                </form>
            <?php endif; ?>
        </div>
        <?php
    }

    public static function handle_export() {
        if (!current_user_can('manage_options')) {
            wp_die('You do not have permission to export content.');
        }

        check_admin_referer(self::NONCE_ACTION, '_cpt_acf_xlsx_nonce');

        if (!class_exists('ZipArchive')) {
            wp_die('The PHP ZipArchive extension is required to generate XLSX files.');
        }

        $post_type = isset($_POST['post_type']) ? sanitize_key(wp_unslash($_POST['post_type'])) : '';
        $valid_types = self::get_custom_post_types();
        $valid_names = wp_list_pluck($valid_types, 'name');

        if (!$post_type || !in_array($post_type, $valid_names, true)) {
            wp_die('Invalid custom post type selected.');
        }

        $format_acf = !empty($_POST['acf_formatted']);
        $taxonomies = self::get_custom_taxonomies($post_type);

        // Pass 1: discover all ACF fields and determine how many continuation
        // columns each source column requires for Excel's cell limit.
        $acf_fields = array();
        $max_chunks = array(
            'post_id'      => 1,
            'post_title'   => 1,
            'post_content' => 1,
        );

        foreach ($taxonomies as $taxonomy) {
            $max_chunks['tax:' . $taxonomy->name] = 1;
        }

        self::iterate_posts($post_type, function($post_id) use (&$acf_fields, &$max_chunks, $taxonomies, $format_acf) {
            $post = get_post($post_id);
            if (!$post) {
                return;
            }

            self::update_chunk_count($max_chunks, 'post_id', (string) $post_id);
            self::update_chunk_count($max_chunks, 'post_title', $post->post_title);
            self::update_chunk_count($max_chunks, 'post_content', $post->post_content);

            foreach ($taxonomies as $taxonomy) {
                $terms = wp_get_object_terms($post_id, $taxonomy->name, array('fields' => 'names'));
                $value = is_wp_error($terms) ? '' : implode(' | ', $terms);
                self::update_chunk_count($max_chunks, 'tax:' . $taxonomy->name, $value);
            }

            if (function_exists('get_fields')) {
                $fields = get_fields($post_id, $format_acf);
                if (is_array($fields)) {
                    foreach ($fields as $field_name => $value) {
                        $field_name = (string) $field_name;
                        $acf_fields[$field_name] = $field_name;
                        $normalized = self::normalize_value($value);
                        if (!isset($max_chunks['acf:' . $field_name])) {
                            $max_chunks['acf:' . $field_name] = 1;
                        }
                        self::update_chunk_count($max_chunks, 'acf:' . $field_name, $normalized);
                    }
                }
            }
        });

        ksort($acf_fields, SORT_NATURAL | SORT_FLAG_CASE);

        $columns = self::build_columns($taxonomies, array_values($acf_fields), $max_chunks);

        try {
            $writer = new CPT_ACF_Simple_XLSX_Writer();
            $writer->add_row(wp_list_pluck($columns, 'label'), true);

            // Pass 2: write the actual rows using the stable columns discovered above.
            self::iterate_posts($post_type, function($post_id) use ($writer, $columns, $format_acf) {
                $post = get_post($post_id);
                if (!$post) {
                    return;
                }

                $acf_values = array();
                if (function_exists('get_fields')) {
                    $fields = get_fields($post_id, $format_acf);
                    if (is_array($fields)) {
                        foreach ($fields as $name => $value) {
                            $acf_values[(string) $name] = self::normalize_value($value);
                        }
                    }
                }

                $taxonomy_cache = array();
                $row = array();

                foreach ($columns as $column) {
                    $value = '';

                    switch ($column['type']) {
                        case 'post_id':
                            $value = (string) $post_id;
                            break;
                        case 'post_title':
                            $value = $post->post_title;
                            break;
                        case 'post_content':
                            $value = $post->post_content;
                            break;
                        case 'taxonomy':
                            $tax_name = $column['name'];
                            if (!array_key_exists($tax_name, $taxonomy_cache)) {
                                $terms = wp_get_object_terms($post_id, $tax_name, array('fields' => 'names'));
                                $taxonomy_cache[$tax_name] = is_wp_error($terms) ? '' : implode(' | ', $terms);
                            }
                            $value = $taxonomy_cache[$tax_name];
                            break;
                        case 'acf':
                            $value = isset($acf_values[$column['name']]) ? $acf_values[$column['name']] : '';
                            break;
                    }

                    $chunks = self::split_excel_cell($value);
                    $chunk_index = $column['chunk'] - 1;
                    $row[] = isset($chunks[$chunk_index]) ? $chunks[$chunk_index] : '';
                }

                $writer->add_row($row, false);
            });

            $filename = $post_type . '-export-' . gmdate('Y-m-d-His') . '.xlsx';
            $writer->output($filename);
        } catch (Throwable $e) {
            wp_die('Export failed: ' . esc_html($e->getMessage()));
        }
    }

    private static function get_custom_post_types() {
        $objects = get_post_types(array('show_ui' => true, '_builtin' => false), 'objects');
        return array_values($objects);
    }

    private static function get_custom_taxonomies($post_type) {
        $objects = get_object_taxonomies($post_type, 'objects');
        $custom = array();

        foreach ($objects as $taxonomy) {
            if (!empty($taxonomy->_builtin)) {
                continue;
            }
            $custom[] = $taxonomy;
        }

        usort($custom, function($a, $b) {
            return strcasecmp($a->label, $b->label);
        });

        return $custom;
    }

    private static function iterate_posts($post_type, callable $callback) {
        $page = 1;
        $statuses = array('publish', 'future', 'draft', 'pending', 'private');

        do {
            $query = new WP_Query(array(
                'post_type'              => $post_type,
                'post_status'            => $statuses,
                'posts_per_page'         => self::BATCH_SIZE,
                'paged'                  => $page,
                'orderby'                => 'ID',
                'order'                  => 'ASC',
                'fields'                 => 'ids',
                'ignore_sticky_posts'    => true,
                'update_post_meta_cache' => false,
                'update_post_term_cache' => false,
            ));

            if (empty($query->posts)) {
                break;
            }

            foreach ($query->posts as $post_id) {
                $callback((int) $post_id);
            }

            $has_more = $page < (int) $query->max_num_pages;
            wp_reset_postdata();
            $page++;
        } while ($has_more);
    }

    private static function build_columns(array $taxonomies, array $acf_fields, array $max_chunks) {
        $columns = array();

        self::append_column_group($columns, 'Post ID', 'post_id', '', $max_chunks['post_id']);
        self::append_column_group($columns, 'Post Title', 'post_title', '', $max_chunks['post_title']);
        self::append_column_group($columns, 'Post Content', 'post_content', '', $max_chunks['post_content']);

        foreach ($taxonomies as $taxonomy) {
            $key = 'tax:' . $taxonomy->name;
            $count = isset($max_chunks[$key]) ? $max_chunks[$key] : 1;
            self::append_column_group($columns, 'Taxonomy: ' . $taxonomy->label, 'taxonomy', $taxonomy->name, $count);
        }

        foreach ($acf_fields as $field_name) {
            $key = 'acf:' . $field_name;
            $count = isset($max_chunks[$key]) ? $max_chunks[$key] : 1;
            self::append_column_group($columns, 'ACF: ' . $field_name, 'acf', $field_name, $count);
        }

        return $columns;
    }

    private static function append_column_group(array &$columns, $label, $type, $name, $count) {
        $count = max(1, (int) $count);
        for ($i = 1; $i <= $count; $i++) {
            $columns[] = array(
                'label' => $i === 1 ? $label : $label . ' (' . $i . ')',
                'type'  => $type,
                'name'  => $name,
                'chunk' => $i,
            );
        }
    }

    private static function update_chunk_count(array &$max_chunks, $key, $value) {
        $count = count(self::split_excel_cell(self::normalize_value($value)));
        if (!isset($max_chunks[$key]) || $count > $max_chunks[$key]) {
            $max_chunks[$key] = $count;
        }
    }

    private static function normalize_value($value) {
        if ($value === null) {
            return '';
        }

        if (is_bool($value)) {
            return $value ? 'true' : 'false';
        }

        if (is_scalar($value)) {
            return (string) $value;
        }

        $json = wp_json_encode(
            $value,
            JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES | JSON_PRETTY_PRINT | JSON_PARTIAL_OUTPUT_ON_ERROR
        );

        return $json !== false ? $json : '';
    }

    private static function split_excel_cell($value) {
        $value = self::normalize_value($value);

        if ($value === '') {
            return array('');
        }

        // Excel's documented maximum is 32,767 characters per cell.
        if (function_exists('mb_strlen') && function_exists('mb_substr')) {
            $length = mb_strlen($value, 'UTF-8');
            if ($length <= self::CELL_LIMIT) {
                return array($value);
            }

            $chunks = array();
            for ($offset = 0; $offset < $length; $offset += self::CELL_LIMIT) {
                $chunks[] = mb_substr($value, $offset, self::CELL_LIMIT, 'UTF-8');
            }
            return $chunks;
        }

        // Fallback when mbstring is unavailable. WordPress normally runs UTF-8,
        // but byte splitting is only used as a last resort.
        if (strlen($value) <= self::CELL_LIMIT) {
            return array($value);
        }

        return str_split($value, self::CELL_LIMIT);
    }
}

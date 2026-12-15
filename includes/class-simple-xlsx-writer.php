<?php

if (!defined('ABSPATH')) {
    exit;
}

/**
 * Minimal XLSX writer with no external PHP library dependency.
 * Uses inline strings so UTF-8 / special characters are preserved.
 */
class CPT_ACF_Simple_XLSX_Writer {
    private $zip;
    private $tmp_dir;
    private $sheet_path;
    private $sheet_handle;
    private $row_number = 0;

    public function __construct() {
        if (!class_exists('ZipArchive')) {
            throw new RuntimeException('The PHP ZipArchive extension is required to generate XLSX files.');
        }

        $this->tmp_dir = trailingslashit(get_temp_dir()) . 'cpt-acf-xlsx-' . wp_generate_uuid4();
        wp_mkdir_p($this->tmp_dir . '/xl/worksheets');
        wp_mkdir_p($this->tmp_dir . '/xl/_rels');
        wp_mkdir_p($this->tmp_dir . '/_rels');
        wp_mkdir_p($this->tmp_dir . '/docProps');

        $this->sheet_path = $this->tmp_dir . '/xl/worksheets/sheet1.xml';
        $this->sheet_handle = fopen($this->sheet_path, 'wb');

        if (!$this->sheet_handle) {
            throw new RuntimeException('Unable to create temporary worksheet file.');
        }

        fwrite($this->sheet_handle, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
        fwrite($this->sheet_handle, '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">');
        fwrite($this->sheet_handle, '<sheetViews><sheetView workbookViewId="0"/></sheetViews>');
        fwrite($this->sheet_handle, '<sheetFormatPr defaultRowHeight="15"/>');
        fwrite($this->sheet_handle, '<sheetData>');
    }

    public function add_row(array $values, $is_header = false) {
        $this->row_number++;
        $row = $this->row_number;
        $style = $is_header ? 1 : 2;

        fwrite($this->sheet_handle, '<row r="' . $row . '">');

        foreach (array_values($values) as $index => $value) {
            $cell_ref = $this->column_name($index + 1) . $row;
            $safe = $this->xml_safe((string) $value);
            fwrite(
                $this->sheet_handle,
                '<c r="' . $cell_ref . '" t="inlineStr" s="' . $style . '"><is><t xml:space="preserve">' . $safe . '</t></is></c>'
            );
        }

        fwrite($this->sheet_handle, '</row>');
    }

    public function output($filename) {
        fwrite($this->sheet_handle, '</sheetData>');
        fwrite($this->sheet_handle, '<autoFilter ref="A1:' . $this->column_name(1) . '1"/>');
        fwrite($this->sheet_handle, '</worksheet>');
        fclose($this->sheet_handle);
        $this->sheet_handle = null;

        $this->write_package_files();

        $xlsx_path = $this->tmp_dir . '/export.xlsx';
        $this->zip = new ZipArchive();
        $result = $this->zip->open($xlsx_path, ZipArchive::CREATE | ZipArchive::OVERWRITE);

        if ($result !== true) {
            throw new RuntimeException('Unable to create XLSX archive.');
        }

        $this->add_directory_to_zip($this->tmp_dir, $this->tmp_dir);
        $this->zip->close();

        if (!file_exists($xlsx_path)) {
            throw new RuntimeException('XLSX file could not be generated.');
        }

        nocache_headers();
        header('Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        header('Content-Disposition: attachment; filename="' . sanitize_file_name($filename) . '"');
        header('Content-Length: ' . filesize($xlsx_path));
        header('X-Content-Type-Options: nosniff');

        readfile($xlsx_path);
        $this->cleanup();
        exit;
    }

    private function write_package_files() {
        file_put_contents($this->tmp_dir . '/[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>');

        file_put_contents($this->tmp_dir . '/_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>');

        file_put_contents($this->tmp_dir . '/xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="Export" sheetId="1" r:id="rId1"/></sheets>
</workbook>');

        file_put_contents($this->tmp_dir . '/xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>');

        file_put_contents($this->tmp_dir . '/xl/styles.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="2">
<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font>
</fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="3">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>');

        $now = gmdate('Y-m-d\TH:i:s\Z');
        file_put_contents($this->tmp_dir . '/docProps/core.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dc:creator>WordPress</dc:creator><cp:lastModifiedBy>WordPress</cp:lastModifiedBy>
<dcterms:created xsi:type="dcterms:W3CDTF">' . esc_html($now) . '</dcterms:created>
<dcterms:modified xsi:type="dcterms:W3CDTF">' . esc_html($now) . '</dcterms:modified>
</cp:coreProperties>');

        file_put_contents($this->tmp_dir . '/docProps/app.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
<Application>WordPress</Application><AppVersion>1.0</AppVersion>
</Properties>');
    }

    private function add_directory_to_zip($dir, $base) {
        $items = new RecursiveIteratorIterator(
            new RecursiveDirectoryIterator($dir, FilesystemIterator::SKIP_DOTS),
            RecursiveIteratorIterator::LEAVES_ONLY
        );

        foreach ($items as $file) {
            if (!$file->isFile()) {
                continue;
            }

            $path = $file->getRealPath();
            if ($path === $this->tmp_dir . '/export.xlsx') {
                continue;
            }

            $relative = ltrim(str_replace($base, '', $path), DIRECTORY_SEPARATOR);
            $relative = str_replace(DIRECTORY_SEPARATOR, '/', $relative);
            $this->zip->addFile($path, $relative);
        }
    }

    private function xml_safe($value) {
        $value = wp_check_invalid_utf8($value, true);
        // Remove control characters not allowed in XML 1.0, preserving tab/newline/CR.
        $value = preg_replace('/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/u', '', $value);
        return htmlspecialchars($value, ENT_QUOTES | ENT_XML1, 'UTF-8');
    }

    private function column_name($number) {
        $name = '';
        while ($number > 0) {
            $number--;
            $name = chr(65 + ($number % 26)) . $name;
            $number = intdiv($number, 26);
        }
        return $name;
    }

    private function cleanup() {
        if (!is_dir($this->tmp_dir)) {
            return;
        }

        $items = new RecursiveIteratorIterator(
            new RecursiveDirectoryIterator($this->tmp_dir, FilesystemIterator::SKIP_DOTS),
            RecursiveIteratorIterator::CHILD_FIRST
        );

        foreach ($items as $item) {
            if ($item->isDir()) {
                @rmdir($item->getRealPath());
            } else {
                @unlink($item->getRealPath());
            }
        }

        @rmdir($this->tmp_dir);
    }
}

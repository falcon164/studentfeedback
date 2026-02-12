<?php
// local/studentfeedback/process.php
// Faithful PHP port of your VB macro SplitSheetIntoTables
// - Requires PhpSpreadsheet installed (Moodle root vendor preferred).
// - Uses Moodle File API to store and serve the resulting XLSX.
//
// Drop this file into local/studentfeedback/process.php (replace the existing one).

defined('MOODLE_INTERNAL') || define('MOODLE_INTERNAL', true);

$LOGFILE = '/tmp/studentfeedback_debug.log';
function sf_log($msg) {
    global $LOGFILE;
    @file_put_contents($LOGFILE, date('c') . ' ' . $msg . PHP_EOL, FILE_APPEND | LOCK_EX);
}

// bootstrap
$cfgpath = __DIR__ . '/../../config.php';
if (!file_exists($cfgpath)) {
    header('Content-Type: text/plain; charset=UTF-8', true, 500);
    echo "This script must run inside Moodle (local/studentfeedback/process.php)\n";
    exit;
}
require_once($cfgpath);
require_once($CFG->libdir . '/adminlib.php');
require_once($CFG->libdir . '/filelib.php');

$context = context_system::instance();
require_login();
require_capability('local/studentfeedback:use', $context);

$PAGE->set_context($context);
$PAGE->set_url(new moodle_url('/local/studentfeedback/process.php'));

// Only accept a POST with file upload and valid sesskey
if ($_SERVER['REQUEST_METHOD'] !== 'POST' || !confirm_sesskey() || empty($_FILES['inputfile'])) {
    redirect(new moodle_url('/local/studentfeedback/index.php'));
}

$uploaded = $_FILES['inputfile'] ?? null;
if (!is_array($uploaded) || $uploaded['error'] !== UPLOAD_ERR_OK) {
    echo $OUTPUT->header();
    echo $OUTPUT->notification('Upload failed. Please try again.', \core\output\notification::NOTIFY_ERROR);
    echo $OUTPUT->footer();
    exit;
}

$ext = strtolower(pathinfo($uploaded['name'], PATHINFO_EXTENSION));
if (!in_array($ext, ['xlsx','xls','ods','csv'])) {
    echo $OUTPUT->header();
    echo $OUTPUT->notification('Invalid file type. Only .xlsx, .xls, .ods or .csv allowed.', \core\output\notification::NOTIFY_ERROR);
    echo $OUTPUT->footer();
    exit;
}

// move uploaded file to temp
$tmpdir = make_temp_directory('local_studentfeedback');
$infile = $tmpdir . '/' . uniqid('in_') . '.' . $ext;
if (!move_uploaded_file($uploaded['tmp_name'], $infile)) {
    echo $OUTPUT->header();
    echo $OUTPUT->notification('Failed to move uploaded file on server.', \core\output\notification::NOTIFY_ERROR);
    echo $OUTPUT->footer();
    exit;
}
sf_log("Uploaded file moved to $infile");

// Load composer autoload (prefer Moodle root)
$autoload_root = $CFG->dirroot . '/vendor/autoload.php';
$autoload_plugin = __DIR__ . '/vendor/autoload.php';
if (file_exists($autoload_root)) {
    require_once($autoload_root);
    sf_log("Loaded autoload from Moodle root");
} elseif (file_exists($autoload_plugin)) {
    require_once($autoload_plugin);
    sf_log("Loaded autoload from plugin vendor");
} else {
    @unlink($infile);
    echo $OUTPUT->header();
    echo $OUTPUT->notification('PhpSpreadsheet not found. Install phpoffice/phpspreadsheet in Moodle root vendor.', \core\output\notification::NOTIFY_ERROR);
    echo $OUTPUT->footer();
    exit;
}

if (!class_exists(\PhpOffice\PhpSpreadsheet\IOFactory::class)) {
    sf_log("PhpSpreadsheet IOFactory missing despite autoload");
    @unlink($infile);
    echo $OUTPUT->header();
    echo $OUTPUT->notification('PhpSpreadsheet autoloaded but IOFactory class not available. Check composer install.', \core\output\notification::NOTIFY_ERROR);
    echo $OUTPUT->footer();
    exit;
}

use PhpOffice\PhpSpreadsheet\Cell\Coordinate;

// --- helper functions that mirror VB helpers --------------------------------
function SafeCellTextVal($c) {
    if ($c === null) return '';
    return trim((string)$c);
}
function SafeCellDoubleVal($c, $defaultVal = 0.0) {
    if ($c === null || $c === '') return $defaultVal;
    return is_numeric($c) ? (double)$c : $defaultVal;
}
function writeA1($sheet, $colIndex, $rowIndex, $value) {
    $addr = Coordinate::stringFromColumnIndex($colIndex) . $rowIndex;
    $sheet->setCellValue($addr, $value);
}
function boldA1($sheet, $colIndex, $rowIndex, $bold = true) {
    $addr = Coordinate::stringFromColumnIndex($colIndex) . $rowIndex;
    $sheet->getStyle($addr)->getFont()->setBold($bold);
}
function wrapA1($sheet, $colIndex, $rowIndex, $wrap = true) {
    $addr = Coordinate::stringFromColumnIndex($colIndex) . $rowIndex;
    $sheet->getStyle($addr)->getAlignment()->setWrapText($wrap);
}
function mergeA1($sheet, $c1, $r1, $c2, $r2) {
    $a = Coordinate::stringFromColumnIndex($c1) . $r1;
    $b = Coordinate::stringFromColumnIndex($c2) . $r2;
    $sheet->mergeCells($a . ':' . $b);
}
function fillGrayRow($sheet, $colStart, $row, $colEnd) {
    $a = Coordinate::stringFromColumnIndex($colStart) . $row;
    $b = Coordinate::stringFromColumnIndex($colEnd) . $row;
    $sheet->getStyle($a . ':' . $b)
        ->getFill()
        ->setFillType(\PhpOffice\PhpSpreadsheet\Style\Fill::FILL_SOLID)
        ->getStartColor()->setRGB('C0C0C0');
}

// --- Read input spreadsheet (Csv reader used for CSV) -----------------------
try {
    if ($ext === 'csv') {
        $reader = \PhpOffice\PhpSpreadsheet\IOFactory::createReader('Csv');
        // VB assumed comma and double-quote
        $reader->setDelimiter(',');
        $reader->setEnclosure('"');
        $reader->setReadDataOnly(true);
        $spreadsheet = $reader->load($infile);
    } else {
        $reader = \PhpOffice\PhpSpreadsheet\IOFactory::createReaderForFile($infile);
        $reader->setReadDataOnly(true);
        $spreadsheet = $reader->load($infile);
    }
} catch (\Throwable $e) {
    sf_log("Failed to load input: " . $e->getMessage());
    @unlink($infile);
    echo $OUTPUT->header();
    echo $OUTPUT->notification('Failed to read uploaded spreadsheet: ' . s($e->getMessage()), \core\output\notification::NOTIFY_ERROR);
    echo $OUTPUT->footer();
    exit;
}

$sheet = $spreadsheet->getActiveSheet();
$highestRow = (int)$sheet->getHighestRow();
$highestColumn = $sheet->getHighestColumn();
$range = 'A1:' . $highestColumn . $highestRow;
$data = $sheet->rangeToArray($range, null, true, true, true);

if (empty($data)) {
    sf_log("No data read");
    @unlink($infile);
    echo $OUTPUT->header();
    echo $OUTPUT->notification('Uploaded file contains no data.', \core\output\notification::NOTIFY_ERROR);
    echo $OUTPUT->footer();
    exit;
}

$lastRow = max(array_keys($data));
sf_log("Read data rows: $lastRow");

// --- Collect unique values in column A preserving first occurrence (VB Collection) -
$uniqueValues = [];
for ($r = 2; $r <= $lastRow; $r++) {
    $v = SafeCellTextVal($data[$r]['A'] ?? '');
    if ($v !== '' && !array_key_exists($v, $uniqueValues)) {
        $uniqueValues[$v] = true;
    }
}
sf_log("Unique A values: " . implode(', ', array_keys($uniqueValues)));

// --- Create output workbook and sheet ---------------------------------------
$out = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
if ($out->getSheetCount() > 0) $out->removeSheetByIndex(0);
$newWs = $out->createSheet();
$newWs->setTitle('SplitTables');

// set Column A width to 48 (VB used newWs.Columns("A").ColumnWidth = 48)
try { $newWs->getColumnDimension('A')->setWidth(48); } catch (\Throwable $e) {}

// main layout loop
$dataRow = 1;

foreach (array_keys($uniqueValues) as $uniqueValue) {
    // find first row matching this unique value to extract header meta (M..S -> cols 13..19)
    $metaRow = null;
    for ($i = 2; $i <= $lastRow; $i++) {
        if (SafeCellTextVal($data[$i]['A'] ?? '') === (string)$uniqueValue) {
            $metaRow = $i;
            break;
        }
    }
    $emailId = $metaRow ? SafeCellTextVal($data[$metaRow]['M'] ?? '') : '';
    $facultyList = $metaRow ? SafeCellTextVal($data[$metaRow]['N'] ?? '') : '';
    $totalStudents = $metaRow ? SafeCellTextVal($data[$metaRow]['O'] ?? '') : '';
    $submittedAnswers = $metaRow ? SafeCellTextVal($data[$metaRow]['P'] ?? '') : '';
    $feedbackActivityName = $metaRow ? SafeCellTextVal($data[$metaRow]['Q'] ?? '') : '';
    $submissionRatio = $metaRow ? SafeCellDoubleVal($data[$metaRow]['R'] ?? 0) : 0.0;
    $additionalInfo = $metaRow ? SafeCellTextVal($data[$metaRow]['S'] ?? '') : '';

    // Write header block - exact VB labels and ordering
    $headerRow = $dataRow;
    writeA1($newWs, 1, $headerRow, "Course Name: " . $uniqueValue);
    writeA1($newWs, 1, $headerRow + 1, "Email id: " . $emailId);
    writeA1($newWs, 1, $headerRow + 2, "Faculty List: " . $facultyList);
    writeA1($newWs, 1, $headerRow + 3, "Total Students: " . $totalStudents);
    writeA1($newWs, 1, $headerRow + 4, "Submitted Answers: " . $submittedAnswers);
    writeA1($newWs, 1, $headerRow + 5, "Feedback Activity Name: " . $feedbackActivityName);
    // Submission Ratio formatted as VB (0.00%)
    writeA1($newWs, 1, $headerRow + 6, "Submission Ratio: " . sprintf('%.2f%%', $submissionRatio * 100));
    writeA1($newWs, 1, $headerRow + 7, "Additional Info: " . $additionalInfo);

    // Column headers from source row 1 (B..J) -> dest cols 1..9 at headerRow+8
    for ($colHeader = 2; $colHeader <= 10; $colHeader++) {
        $colLetter = Coordinate::stringFromColumnIndex($colHeader);
        $val = SafeCellTextVal($data[1][$colLetter] ?? '');
        writeA1($newWs, $colHeader - 1, $headerRow + 8, $val);
    }

    // apply gray background and wrap to that header row across 1..9 exactly as VB
    try { fillGrayRow($newWs, 1, $headerRow + 8, 9); } catch (\Throwable $e) {}
    for ($cc = 1; $cc <= 9; $cc++) {
        wrapA1($newWs, $cc, $headerRow + 8, true);
    }

    // Copy table rows (B..J -> dest 1..9) skipping rows where source col I == "0"
    $dataRow = $headerRow + 9;
    $currentCValue = "";
    $startRow = $dataRow;

    for ($i = 2; $i <= $lastRow; $i++) {
        // NEW RULE: also skip rows where source column C is empty — these are the K/L-only rows
        if (SafeCellTextVal($data[$i]['A'] ?? '') === (string)$uniqueValue
            && SafeCellTextVal($data[$i]['I'] ?? '') !== '0'
            && SafeCellTextVal($data[$i]['C'] ?? '') !== '') {

            // copy B..J to dest 1..9
            for ($c = 2; $c <= 10; $c++) {
                $colLetter = Coordinate::stringFromColumnIndex($c);
                $val = $data[$i][$colLetter] ?? '';
                writeA1($newWs, $c - 1, $dataRow, $val);
            }
            // wrap entire dest row 1..9 like VB did
            for ($wrapc = 1; $wrapc <= 9; $wrapc++) wrapA1($newWs, $wrapc, $dataRow, true);

            // VB merges dest column 9 when value in source column C changes, but only if currentCValue <> ""
            $thisC = SafeCellTextVal($data[$i]['C'] ?? '');
            if ($thisC !== $currentCValue) {
                if ($currentCValue !== "") {
                    // close previous group: merge dest col 9 from startRow .. dataRow-1
                    $endRow = $dataRow - 1;
                    if ($endRow >= $startRow) {
                        try { mergeA1($newWs, 9, $startRow, 9, $endRow); } catch (\Throwable $e) {}
                    }
                }
                $currentCValue = $thisC;
                $startRow = $dataRow;
            }
            $dataRow++;
        }
    }
    // after loop, final merge if currentCValue not empty
    if ($currentCValue !== "") {
        $endRow = $dataRow - 1;
        if ($endRow >= $startRow) {
            try { mergeA1($newWs, 9, $startRow, 9, $endRow); } catch (\Throwable $e) {}
        }
    }

    // Add K and L responses split by literal "Response #"
    $paragraphRow = $dataRow;
    for ($i = 2; $i <= $lastRow; $i++) {
        if (SafeCellTextVal($data[$i]['A'] ?? '') === (string)$uniqueValue) {
            $kValue = SafeCellTextVal($data[$i]['K'] ?? '');
            $lValue = SafeCellTextVal($data[$i]['L'] ?? '');

            // K responses (same checks and phrasing as VB)
            if ($kValue !== "" && strtoupper($kValue) !== "N/A" && substr($kValue, 0, 1) !== "#") {
                writeA1($newWs, 1, $paragraphRow, "What aspects of the course / instructor helped your learning the most?");
                boldA1($newWs, 1, $paragraphRow, true);
                // split on "Response #"
                $responses = preg_split('/Response #/i', $kValue);
                foreach ($responses as $resp) {
                    $resp = trim($resp);
                    if ($resp !== "") {
                        writeA1($newWs, 1, $paragraphRow + 1, "Response #" . $resp);
                        wrapA1($newWs, 1, $paragraphRow + 1, true);
                        // merge across columns 1..9 for this response (VB merged same)
                        try { mergeA1($newWs, 1, $paragraphRow + 1, 9, $paragraphRow + 1); } catch (\Throwable $e) {}
                        $paragraphRow = $paragraphRow + 1;
                    }
                }
                $paragraphRow = $paragraphRow + 1;
            }

            // L responses
            if ($lValue !== "" && strtoupper($lValue) !== "N/A" && substr($lValue, 0, 1) !== "#") {
                writeA1($newWs, 1, $paragraphRow, "Do you have any specific recommendations for improving this course (including the teaching by the instructor)?");
                boldA1($newWs, 1, $paragraphRow, true);
                $responses = preg_split('/Response #/i', $lValue);
                foreach ($responses as $resp) {
                    $resp = trim($resp);
                    if ($resp !== "") {
                        writeA1($newWs, 1, $paragraphRow + 1, "Response #" . $resp);
                        wrapA1($newWs, 1, $paragraphRow + 1, true);
                        try { mergeA1($newWs, 1, $paragraphRow + 1, 9, $paragraphRow + 1); } catch (\Throwable $e) {}
                        $paragraphRow = $paragraphRow + 1;
                    }
                }
                $paragraphRow = $paragraphRow + 1;
            }
        }
    }

    // Move dataRow to after paragraphs (same as VB sets dataRow = paragraphRow + 1)
    $dataRow = $paragraphRow + 1;
} // next uniqueValue

// VB sets newWs.Columns("R").NumberFormat = "0.00%" and AutoFit
try {
    $newWs->getStyle('R:R')->getNumberFormat()->setFormatCode('0.00%');
} catch (\Throwable $e) {}
try {
    $newWs->getColumnDimension('R')->setAutoSize(true);
} catch (\Throwable $e) {}

// Save output to temp XLSX and serve using Moodle File API
$outFile = $tmpdir . '/' . uniqid('out_') . '.xlsx';
try {
    $writer = \PhpOffice\PhpSpreadsheet\IOFactory::createWriter($out, 'Xlsx');
    $writer->save($outFile);
    sf_log("Processed XLSX saved to $outFile");
} catch (\Throwable $e) {
    sf_log("Failed to write output XLSX: " . $e->getMessage());
    @unlink($infile);
    echo $OUTPUT->header();
    echo $OUTPUT->notification('Failed to write result file: ' . s($e->getMessage()), \core\output\notification::NOTIFY_ERROR);
    echo $OUTPUT->footer();
    exit;
}

$fs = get_file_storage();
$file_record = [
    'contextid' => $context->id,
    'component' => 'local_studentfeedback',
    'filearea'  => 'processed',
    'itemid'    => time(),
    'filepath'  => '/',
    'filename'  => 'studentfeedback_' . date('Ymd_His') . '.xlsx'
];

try {
    $storedfile = $fs->create_file_from_pathname($file_record, $outFile);
    @unlink($infile);
    @unlink($outFile);
    send_stored_file($storedfile, 0, 0, true);
    exit;
} catch (\Throwable $e) {
    sf_log("Failed to store/serve output: " . $e->getMessage());
    @unlink($infile);
    @unlink($outFile);
    echo $OUTPUT->header();
    echo $OUTPUT->notification('Failed to store/serve result file: ' . s($e->getMessage()), \core\output\notification::NOTIFY_ERROR);
    echo $OUTPUT->footer();
    exit;
}

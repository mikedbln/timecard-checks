<?php
/**
 * Plugin Name: Timecard Checks (WP)
 * Description: Parse Timecard PDF/Excel + Flex ZIPs, run checks, and export Excel. Shortcode: [timecard_checks]
 * Version: 1.0.0
 * Author: You
 */

if (!defined('ABSPATH')) exit;

require_once __DIR__ . '/vendor/autoload.php';

use Smalot\PdfParser\Parser as PdfParser;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;

class WP_Timecard_Checks {

    const SLUG = 'timecard-checks';
    const NONCE = 'timecard_checks_nonce';
    const UPLOAD_DIR = 'timecard-checks';

    public function __construct() {
        add_shortcode('timecard_checks', [$this, 'shortcode']);
        add_action('init', [$this, 'maybe_handle_form']);
    }

    public function shortcode() {
        ob_start();
        $action = esc_url(admin_url('admin-post.php'));
        $nonce = wp_create_nonce(self::NONCE);
        ?>
        <div class="timecard-checks">
            <h2>Timecard Checks</h2>
            <form action="<?php echo $action; ?>" method="post" enctype="multipart/form-data">
                <input type="hidden" name="action" value="timecard_checks_run" />
                <input type="hidden" name="timecard_checks_nonce" value="<?php echo esc_attr($nonce); ?>" />
                <fieldset style="border:1px solid #ccc;padding:12px;margin-bottom:12px;">
                    <legend>Timecard Report</legend>
                    <label>Upload Timecard (PDF or Excel):</label><br/>
                    <input type="file" name="timecard_file" accept=".pdf,.xlsx,.xls" required>
                </fieldset>

                <fieldset style="border:1px solid #ccc;padding:12px;margin-bottom:12px;">
                    <legend>Break Utilization (Flex) - Optional</legend>
                    <div>Week 1 Zip: <input type="file" name="week1_zip" accept=".zip" /></div>
                    <div>Week 1 Start (YYYY-MM-DD): <input type="text" name="week1_start" placeholder="2025-09-07" /></div>
                    <div>Week 2 Zip: <input type="file" name="week2_zip" accept=".zip" /></div>
                    <div>Week 2 Start (YYYY-MM-DD): <input type="text" name="week2_start" placeholder="2025-09-14" /></div>
                </fieldset>

                <button type="submit">Run</button>
            </form>
            <?php if (!empty($_GET['timecard_checks_result'])): 
                $file_url = esc_url_raw($_GET['timecard_checks_result']);
            ?>
                <p style="margin-top:16px;">
                    ✅ Done. <a href="<?php echo esc_url($file_url); ?>" target="_blank" rel="noopener">Download timecard_checks.xlsx</a>
                </p>
            <?php endif; ?>
        </div>
        <?php
        return ob_get_clean();
    }

    public function maybe_handle_form() {
        add_action('admin_post_timecard_checks_run', [$this, 'handle_run']);
        add_action('admin_post_nopriv_timecard_checks_run', [$this, 'handle_run']);
    }

    private static function uploads_dir() {
        $wp_upload_dir = wp_upload_dir();
        $dir = trailingslashit($wp_upload_dir['basedir']) . self::UPLOAD_DIR;
        if (!file_exists($dir)) {
            wp_mkdir_p($dir);
        }
        return [$dir, $wp_upload_dir['baseurl'] . '/' . self::UPLOAD_DIR];
    }

    // ---------- Name normalization / aliasing ----------
    private function canon_first_last(string $raw = null): string {
        $s = strtolower(preg_replace('/[^A-Za-z0-9\s]/', ' ', $raw ?? ''));
        $toks = array_values(array_filter(preg_split('/\s+/', $s)));
        if (count($toks) >= 2) $key = $toks[0] . $toks[count($toks)-1];
        elseif (count($toks) === 1) $key = $toks[0];
        else $key = '';
        $key = preg_replace('/[^a-z0-9]/', '', $key);

        // Aliases (extend as needed)
        $aliases = [
            'jianyangyu' => 'jianyu',
            'awungzelaczeff' => 'awungzeff',
            'guillorymelvin' => 'guillorymelvin',
        ];
        return $aliases[$key] ?? $key;
    }

    // ---------- Time parsing ----------
    private function parse_time_on_date(?string $date, ?string $time) {
        if (!$date || !$time) return null;
        $t = str_replace(' ', '', $time);
        $cands = [
            'm/d/Yg:ia','m/d/Yga','m/d/Y g:ia','m/d/Y ga',
            'm/d/YG:i','m/d/Y G:i', // fallback 24h if needed
        ];
        foreach ($cands as $fmt) {
            $dt = DateTime::createFromFormat($fmt, $date . ' ' . $time);
            if ($dt instanceof DateTime) return $dt;
            $dt = DateTime::createFromFormat($fmt, $date . $t);
            if ($dt instanceof DateTime) return $dt;
        }
        return null;
    }

    // ---------- Timecard parsing (PDF and Excel) ----------
    private function parse_timecard_pdf_structured(string $pdfPath): array {
        // Returns array of rows: [Employee, Pay_Code, Date, Time_In, Time_Out, Hours, Department]
        $parser = new PdfParser();
        $pdf = $parser->parseFile($pdfPath);
        $text = $pdf->getText();
        $lines = preg_split('/\r\n|\r|\n/', $text);

        $records = [];
        $current_employee = null;

        for ($i=0; $i<count($lines); $i++) {
            $line = trim($lines[$i]);

            // Name block: two alpha lines then an ID (alnum len>=6)
            if (preg_match("/^[A-Za-z' -]+$/", $line)) {
                if (isset($lines[$i+1], $lines[$i+2])) {
                    $ln2 = trim($lines[$i+1]);
                    $ln3 = trim($lines[$i+2]);
                    if (preg_match("/^[A-Za-z' -]+$/", $ln2) && preg_match("/^[A-Z0-9]{6,}$/", $ln3)) {
                        $current_employee = trim($line . ' ' . $ln2);
                        $i += 2;
                        continue;
                    }
                }
            }

            // Shift marker "W" or "P"
            if ($line === 'W' || $line === 'P') {
                $pay_code = $line;
                $date = $time_in_out = $hours = $dept = null;

                for ($j=1; $j<=8 && isset($lines[$i+$j]); $j++) {
                    $nxt = trim($lines[$i+$j]);
                    if (preg_match('/(\d{1,2}\/\d{1,2}\/\d{4})/', $nxt, $m)) {
                        $date = $m[1];
                    } elseif (strpos($nxt, '-') !== false && preg_match('/\d/', $nxt)) {
                        $time_in_out = $nxt;
                    } elseif (preg_match('/^\d+(\.\d+)?$/', $nxt)) {
                        $hours = (float)$nxt;
                    } elseif (preg_match('/^[A-Za-z0-9]+$/', $nxt)) {
                        $dept = $nxt;
                    }
                }

                $time_in = $time_out = null;
                if ($time_in_out && strpos($time_in_out, '-') !== false) {
                    $parts = array_map('trim', explode('-', $time_in_out));
                    if (count($parts) === 2) { $time_in = $parts[0]; $time_out = $parts[1]; }
                }

                $records[] = [
                    'Employee'   => $current_employee,
                    'Pay_Code'   => $pay_code,
                    'Date'       => $date ? date('m/d/Y', strtotime($date)) : null,
                    'Time_In'    => $time_in,
                    'Time_Out'   => $time_out,
                    'Hours'      => $hours ? (float)$hours : 0.0,
                    'Department' => $dept,
                ];
            }
        }
        return $records;
    }

    private function parse_timecard_excel(string $xlsxPath): array {
        // Minimal fallback: return unique "First Last" if sheet has name cols
        $reader = \PhpOffice\PhpSpreadsheet\IOFactory::createReaderForFile($xlsxPath);
        $spreadsheet = $reader->load($xlsxPath);
        $sheet = $spreadsheet->getSheet(0);
        $rows = $sheet->toArray();

        $names = [];
        foreach ($rows as $r) {
            if (!empty($r[0]) && !empty($r[1])) {
                $a = strtolower($r[0]); $b = strtolower($r[1]);
                if (strpos($a, 'first') !== false || strpos($a, 'date') !== false) continue;
                $names[] = ucwords(trim($r[0].' '.$r[1]));
            }
        }
        $names = array_values(array_unique($names));
        $out = [];
        foreach ($names as $nm) $out[] = ['Employee'=>$nm];
        return $out; // No shifts here; checks need PDF to be meaningful.
    }

    // ---------- App (Flex) logs from ZIP ----------
    private function read_zip_csvs_to_df(string $zipTmpPath, string $weekLabel): array {
        $out = [];
        $zip = new ZipArchive();
        if ($zip->open($zipTmpPath) === TRUE) {
            for ($i=0; $i<$zip->numFiles; $i++) {
                $name = $zip->getNameIndex($i);
                if (strtolower(substr($name, -4)) !== '.csv') continue;
                $stream = $zip->getStream($name);
                if (!$stream) continue;

                $rows = [];
                while (($line = fgets($stream)) !== false) $rows[] = rtrim($line, "\r\n");
                fclose($stream);

                // Header at row 16 (index 15)
                if (count($rows) < 16) continue;
                $header = str_getcsv($rows[15]);
                $dataRows = array_slice($rows, 16);

                // Normalize columns
                $map = [];
                foreach ($header as $idx => $col) {
                    $norm = $col;
                    if ($col === 'DA Name:' || $col === 'DA Name (Employee)') $norm = 'DA Name';
                    $map[$idx] = $norm;
                }

                foreach ($dataRows as $dr) {
                    if (trim($dr) === '') continue;
                    $cols = str_getcsv($dr);
                    $row = [];
                    foreach ($cols as $idx => $val) {
                        $key = $map[$idx] ?? ('c'.$idx);
                        $row[$key] = $val;
                    }
                    $row['Week'] = $weekLabel;
                    $row['Source'] = 'Flex';
                    $row['__csv_file'] = $name;
                    // Keep only certain fields if present
                    $row2 = [
                        'DA Name' => $row['DA Name'] ?? null,
                        'Break Start Time' => $row['Break Start Time'] ?? null,
                        'Break End Time' => $row['Break End Time'] ?? null,
                        'Break Duration in Minutes' => isset($row['Break Duration in Minutes']) ? (float)$row['Break Duration in Minutes'] : null,
                        'Week' => $row['Week'],
                        'Source' => $row['Source'],
                        '__csv_file' => $row['__csv_file'],
                    ];
                    $out[] = $row2;
                }
            }
            $zip->close();
        }
        return $out;
    }

    private function app_breaks_with_dates(array $rows, ?string $week_start_str): array {
        $out = [];
        $week_start = $week_start_str ? DateTime::createFromFormat('Y-m-d', $week_start_str) : null;

        foreach ($rows as $r) {
            $fname = (string)($r['__csv_file'] ?? '');
            $dateStr = null;

            if ($week_start) {
                if (preg_match('/[Dd]ay\s*([0-9]+)/', $fname, $m)) {
                    $day = max(1, intval($m[1]));
                    $d = clone $week_start;
                    $d->modify('+' . ($day - 1) . ' days');
                    $dateStr = $d->format('m/d/Y');
                }
            }
            if (!$dateStr) {
                $bs = (string)($r['Break Start Time'] ?? '');
                $be = (string)($r['Break End Time'] ?? '');
                if (preg_match('/(\d{1,2}\/\d{1,2}\/\d{4})/', $bs, $m)) $dateStr = $m[1];
                elseif (preg_match('/(\d{1,2}\/\d{1,2}\/\d{4})/', $be, $m)) $dateStr = $m[1];
            }

            $emp = (string)($r['DA Name'] ?? '');
            $empKey = $this->canon_first_last($emp);

            $startDT = $dateStr ? $this->parse_time_on_date($dateStr, (string)($r['Break Start Time'] ?? '')) : null;
            $endDT   = $dateStr ? $this->parse_time_on_date($dateStr, (string)($r['Break End Time'] ?? '')) : null;

            $out[] = [
                'Employee' => $emp,
                'EmpKey'   => $empKey,
                'Date'     => $dateStr,
                'Break_Start' => $r['Break Start Time'] ?? null,
                'Break_End'   => $r['Break End Time'] ?? null,
                'Break_Minutes' => isset($r['Break Duration in Minutes']) ? (float)$r['Break Duration in Minutes'] : null,
                'StartDT' => $startDT,
                'EndDT'   => $endDT,
                'Week'    => $r['Week'] ?? null,
            ];
        }
        return $out;
    }

    // ---------- Aggregates ----------
    private function timecard_daily_aggregates(array $shifts): array {
        // adds StartDT/EndDT and returns [$per_shift, $daily]
        $per = [];
        foreach ($shifts as $r) {
            if (empty($r['Employee']) || empty($r['Date'])) continue;
            $row = $r;
            $row['Employee_Display'] = $r['Employee'];
            $row['EmpKey'] = $this->canon_first_last($r['Employee']);
            $row['StartDT'] = $this->parse_time_on_date($r['Date'], $r['Time_In'] ?? '');
            $row['EndDT']   = $this->parse_time_on_date($r['Date'], $r['Time_Out'] ?? '');
            $per[] = $row;
        }

        // group by EmpKey + Date
        $daily = [];
        $by = [];
        foreach ($per as $r) {
            $k = $r['EmpKey'].'|'.$r['Date'];
            if (!isset($by[$k])) $by[$k] = [];
            $by[$k][] = $r;
        }
        foreach ($by as $k => $rows) {
            usort($rows, function($a,$b){
                $sa = $a['StartDT']? $a['StartDT']->getTimestamp() : 0;
                $sb = $b['StartDT']? $b['StartDT']->getTimestamp() : 0;
                return $sa <=> $sb;
            });
            $totalH = 0.0;
            foreach ($rows as $r) $totalH += (float)($r['Hours'] ?? 0.0);

            $gaps = 0.0;
            for ($i=0; $i<count($rows)-1; $i++) {
                $e1 = $rows[$i]['EndDT'] ?? null;
                $s2 = $rows[$i+1]['StartDT'] ?? null;
                if ($e1 && $s2) {
                    $diff = ($s2->getTimestamp() - $e1->getTimestamp())/60.0;
                    if ($diff > 0) $gaps += $diff;
                }
            }
            $daily[] = [
                'EmpKey' => $rows[0]['EmpKey'],
                'Employee_Display' => $rows[0]['Employee_Display'],
                'Date' => $rows[0]['Date'],
                'Total_Hours_Worked' => round($totalH, 2),
                'Break_Minutes' => round($gaps, 1),
            ];
        }

        return [$per, $daily];
    }

    // ---------- Checks ----------
    private function worked_more_than_4_days(array $daily): array {
        // WeekStart: Sunday
        $out = [];
        $group = [];
        foreach ($daily as $r) {
            $dt = DateTime::createFromFormat('m/d/Y', $r['Date']);
            if (!$dt) continue;
            // Compute Sunday of that week
            $ws = clone $dt;
            $weekday = (int)$ws->format('w'); // 0=Sun
            $ws->modify('-'.$weekday.' days');
            $wkKey = $r['EmpKey'].'|'.$ws->format('Y-m-d');

            if (!isset($group[$wkKey])) $group[$wkKey] = ['dates'=>[], 'Employee_Display'=>$r['Employee_Display']];
            if (($r['Total_Hours_Worked'] ?? 0) > 0) $group[$wkKey]['dates'][$r['Date']] = true;
        }
        foreach ($group as $key => $val) {
            list($empkey,$weekStart) = explode('|',$key);
            $days = count($val['dates']);
            if ($days > 4) {
                $out[] = [
                    'Employee' => $val['Employee_Display'],
                    'WeekStart' => $weekStart,
                    'DatesWorked' => implode(', ', array_keys($val['dates'])),
                ];
            }
        }
        return $out;
    }

    private function worked_more_than_11_hours(array $per_shift): array {
        $agg = [];
        foreach ($per_shift as $r) {
            $k = $r['Employee_Display'].'|'.$r['Date'];
            if (!isset($agg[$k])) $agg[$k] = 0.0;
            $agg[$k] += (float)($r['Hours'] ?? 0.0);
        }
        $out = [];
        foreach ($agg as $k => $hrs) {
            if ($hrs > 11.0) {
                list($emp,$date) = explode('|',$k);
                $out[] = ['Employee'=>$emp, 'Date'=>$date, 'Total_Hours_Worked'=>round($hrs,2)];
            }
        }
        return $out;
    }

    private function breaks_under_30(array $daily): array {
        $out = [];
        foreach ($daily as $r) {
            if (($r['Break_Minutes'] ?? 0) < 30.0 && ($r['Total_Hours_Worked'] ?? 0) > 5.0) {
                $out[] = [
                    'Employee' => $r['Employee_Display'],
                    'Date' => $r['Date'],
                    'Break_Minutes' => $r['Break_Minutes'],
                    'Total_Hours_Worked' => $r['Total_Hours_Worked'],
                ];
            }
        }
        return $out;
    }

    // ---------- Break comparison (Timecard vs App) ----------
    private function compare_breaks(array $per_shift, array $daily, array $app_breaks, int $tolerance_min = 3): array {
        $tol = $tolerance_min * 60;
        // Build tc breaks map
        $tc_map = []; // [emp|date] => [ [start,end,dur_min], ... ]
        $group = [];
        foreach ($per_shift as $r) {
            $k = $r['EmpKey'].'|'.$r['Date'];
            if (!isset($group[$k])) $group[$k] = [];
            $group[$k][] = $r;
        }
        foreach ($group as $k => $rows) {
            usort($rows, function($a,$b){
                $sa = $a['StartDT']? $a['StartDT']->getTimestamp() : 0;
                $sb = $b['StartDT']? $b['StartDT']->getTimestamp() : 0;
                return $sa <=> $sb;
            });
            $list = [];
            for ($i=0; $i<count($rows)-1; $i++) {
                $e1 = $rows[$i]['EndDT'] ?? null;
                $s2 = $rows[$i+1]['StartDT'] ?? null;
                if ($e1 && $s2) {
                    $diff = ($s2->getTimestamp() - $e1->getTimestamp())/60.0;
                    if ($diff > 0) $list[] = [$e1, $s2, round($diff,1)];
                }
            }
            if ($list) $tc_map[$k] = $list;
        }

        // App map
        $app_map = []; // [emp|date] => [ [start,end,dur_min], ... ]
        foreach ($app_breaks as $r) {
            if (empty($r['Date'])) continue;
            $k = $r['EmpKey'].'|'.$r['Date'];
            if (!isset($app_map[$k])) $app_map[$k] = [];
            $s = $r['StartDT']; $e = $r['EndDT'];
            if ($s && $e) $app_map[$k][] = [$s, $e, (float)($r['Break_Minutes'] ?? 0.0)];
        }

        // Name map
        $name_map = [];
        foreach ($daily as $d) $name_map[$d['EmpKey']] = $d['Employee_Display'];

        $rows_out = [];
        $keys = array_unique(array_merge(array_keys($tc_map), array_keys($app_map)));
        foreach ($keys as $k) {
            list($empkey,$date) = explode('|',$k);
            $disp = $name_map[$empkey] ?? $empkey;
            $tc_list = $tc_map[$k] ?? [];
            $ap_list = $app_map[$k] ?? [];

            // match candidates within ±tolerance on both start and end; keep single longest
            $best = null; $bestScore = -1;
            foreach ($tc_list as $tb) {
                list($bs,$be,$bmin) = $tb;
                foreach ($ap_list as $ab) {
                    list($as,$ae,$amin) = $ab;
                    $okStart = abs(($as->getTimestamp()) - ($bs->getTimestamp())) <= $tol;
                    $okEnd   = abs(($ae->getTimestamp()) - ($be->getTimestamp())) <= $tol;
                    if ($okStart && $okEnd) {
                        $score = max($bmin ?? 0.0, $amin ?? 0.0);
                        if ($score > $bestScore) { $bestScore = $score; $best = [$bs,$be,$bmin,$as,$ae,$amin]; }
                    }
                }
            }
            if ($best) {
                list($bs,$be,$bmin,$as,$ae,$amin) = $best;
                $rows_out[] = [
                    'Employee'=>$disp, 'Date'=>$date, 'Source'=>'Match',
                    'ADP_Break_Start'=>$bs->format('Y-m-d H:i'),
                    'ADP_Break_End'=>$be->format('Y-m-d H:i'),
                    'TC_Duration_Min'=>$bmin,
                    'Flex_Break_Start'=>$as->format('Y-m-d H:i'),
                    'Flex_Break_End'=>$ae->format('Y-m-d H:i'),
                    'APP_Duration_Min'=>$amin,
                    'AlignedWithin3Min'=>true
                ];
            } else {
                foreach ($tc_list as $tb) {
                    list($bs,$be,$bmin) = $tb;
                    $rows_out[] = [
                        'Employee'=>$disp, 'Date'=>$date, 'Source'=>'TimecardOnly',
                        'ADP_Break_Start'=>$bs->format('Y-m-d H:i'),
                        'ADP_Break_End'=>$be->format('Y-m-d H:i'),
                        'TC_Duration_Min'=>$bmin,
                        'Flex_Break_Start'=>null,'Flex_Break_End'=>null,'APP_Duration_Min'=>null,
                        'AlignedWithin3Min'=>false
                    ];
                }
                foreach ($ap_list as $ab) {
                    list($as,$ae,$amin) = $ab;
                    $rows_out[] = [
                        'Employee'=>$disp, 'Date'=>$date, 'Source'=>'AppOnly',
                        'ADP_Break_Start'=>null,'ADP_Break_End'=>null,'TC_Duration_Min'=>null,
                        'Flex_Break_Start'=>$as->format('Y-m-d H:i'),
                        'Flex_Break_End'=>$ae->format('Y-m-d H:i'),
                        'APP_Duration_Min'=>$amin,
                        'AlignedWithin3Min'=>false
                    ];
                }
            }
        }
        return $rows_out;
    }

    // ---------- Excel output ----------
    private function to_excel(array $worked_4, array $worked_11, array $breaks_u30, array $all_breaks, array $summary, string $savePath): string {
        $ss = new Spreadsheet();

        $makeSheet = function($title, $headers, $rows) use ($ss) {
            $sheet = $ss->createSheet();
            $sheet->setTitle(substr($title,0,31));
            // headers
            foreach ($headers as $i=>$h) $sheet->setCellValueByColumnAndRow($i+1, 1, $h);
            // rows
            $rIdx = 2;
            foreach ($rows as $r) {
                $c = 1;
                foreach ($headers as $h) {
                    $sheet->setCellValueByColumnAndRow($c, $rIdx, $r[$h] ?? null);
                    $c++;
                }
                $rIdx++;
            }
            // simple auto-size
            foreach (range(1, count($headers)) as $col) {
                $sheet->getColumnDimensionByColumn($col)->setAutoSize(true);
            }
            return $sheet;
        };

        // First sheet becomes index 0; remove default first sheet after adding all
        $ss->removeSheetByIndex(0);

        $makeSheet('Worked_4Days', ['Employee','WeekStart','DatesWorked'], $worked_4);
        $makeSheet('Worked_11Hours', ['Employee','Date','Total_Hours_Worked'], $worked_11);
        $allSheet = $makeSheet('All_Breaks', [
            'Employee','Date','Source','ADP_Break_Start','ADP_Break_End','TC_Duration_Min',
            'Flex_Break_Start','Flex_Break_End','APP_Duration_Min','AlignedWithin3Min'
        ], $all_breaks);
        $makeSheet('Breaks_Under30', ['Employee','Date','Break_Minutes','Total_Hours_Worked'], $breaks_u30);
        $makeSheet('Summary', ['Employee','DaysWorked','>11hr_Days','<30min_Break_Days','Break_Mismatch_Days'], $summary);

        // Simple conditional formatting for All_Breaks mismatches
        // (PhpSpreadsheet advanced CF setup omitted for brevity; this is a basic example)
        // NOTE: PhpSpreadsheet CF APIs exist; implement as needed in your environment.

        $writer = new Xlsx($ss);
        $writer->save($savePath);
        return $savePath;
    }

    // ---------- Main handler ----------
    public function handle_run() {
        if (!isset($_POST['timecard_checks_nonce']) || !wp_verify_nonce($_POST['timecard_checks_nonce'], self::NONCE)) {
            wp_die('Invalid request.');
        }

        [$dir, $baseurl] = self::uploads_dir();
        $tmp_pdf = $tmp_excel = $tmp_w1 = $tmp_w2 = null;

        // Save uploads to temp paths
        if (!empty($_FILES['timecard_file']['tmp_name'])) {
            $ext = strtolower(pathinfo($_FILES['timecard_file']['name'], PATHINFO_EXTENSION));
            $tmp_tc = $dir . '/tc_' . time() . '.' . $ext;
            move_uploaded_file($_FILES['timecard_file']['tmp_name'], $tmp_tc);
        } else {
            wp_redirect(add_query_arg('timecard_checks_result', '', wp_get_referer()));
            exit;
        }

        if (!empty($_FILES['week1_zip']['tmp_name'])) {
            $tmp_w1 = $dir . '/w1_' . time() . '.zip';
            move_uploaded_file($_FILES['week1_zip']['tmp_name'], $tmp_w1);
        }
        if (!empty($_FILES['week2_zip']['tmp_name'])) {
            $tmp_w2 = $dir . '/w2_' . (time()+1) . '.zip';
            move_uploaded_file($_FILES['week2_zip']['tmp_name'], $tmp_w2);
        }
        $week1_start = !empty($_POST['week1_start']) ? sanitize_text_field($_POST['week1_start']) : null;
        $week2_start = !empty($_POST['week2_start']) ? sanitize_text_field($_POST['week2_start']) : null;

        // Parse timecard
        $shifts = [];
        $ext = strtolower(pathinfo($tmp_tc, PATHINFO_EXTENSION));
        if ($ext === 'pdf') {
            $shifts = $this->parse_timecard_pdf_structured($tmp_tc);
        } else {
            $shifts = $this->parse_timecard_excel($tmp_tc);
        }

        // If shifts look valid (have the columns), do aggregates
        $have_cols = !empty($shifts) && isset($shifts[0]['Pay_Code'], $shifts[0]['Date'], $shifts[0]['Time_In'], $shifts[0]['Time_Out'], $shifts[0]['Hours']);
        if ($have_cols) {
            [$per_shift, $daily] = $this->timecard_daily_aggregates($shifts);
        } else {
            $per_shift = [];
            $daily = [];
        }

        // Checks
        $w4 = !empty($daily) ? $this->worked_more_than_4_days($daily) : [];
        $w11 = !empty($per_shift) ? $this->worked_more_than_11_hours($per_shift) : [];
        $bu30 = !empty($daily) ? $this->breaks_under_30($daily) : [];

        // App logs
        $app_all = [];
        if ($tmp_w1 && $week1_start) {
            $rows = $this->read_zip_csvs_to_df($tmp_w1, 'Week1');
            $a1 = $this->app_breaks_with_dates($rows, $week1_start);
            $app_all = array_merge($app_all, $a1);
        }
        if ($tmp_w2 && $week2_start) {
            $rows = $this->read_zip_csvs_to_df($tmp_w2, 'Week2');
            $a2 = $this->app_breaks_with_dates($rows, $week2_start);
            $app_all = array_merge($app_all, $a2);
        }

        // Compare breaks
        $all_breaks = [];
        if (!empty($per_shift) && !empty($app_all)) {
            $all_breaks = $this->compare_breaks($per_shift, $daily, $app_all, 3);
        }

        // Summary
        $gt11_set = [];
        foreach ($w11 as $r) { $gt11_set[$r['Employee'].'|'.$r['Date']] = true; }
        $lt30_set = [];
        foreach ($bu30 as $r) { $lt30_set[$r['Employee'].'|'.$r['Date']] = true; }
        $mis_map = [];
        foreach ($all_breaks as $r) {
            if (($r['Source'] ?? '') !== 'Match') {
                $mis_map[$r['Employee'].'|'.$r['Date']] = true;
            }
        }
        // Days worked per employee
        $by_emp = [];
        foreach ($daily as $r) {
            $emp = $r['Employee_Display'];
            if (!isset($by_emp[$emp])) $by_emp[$emp] = ['dates'=>[]];
            if (($r['Total_Hours_Worked'] ?? 0) > 0) $by_emp[$emp]['dates'][$r['Date']] = true;
        }
        $summary = [];
        foreach ($by_emp as $emp => $v) {
            $daysWorked = count($v['dates']);
            $over11 = 0; $under30 = 0; $breakMis = 0;
            foreach ($v['dates'] as $d => $_) {
                if (isset($gt11_set[$emp.'|'.$d])) $over11++;
                if (isset($lt30_set[$emp.'|'.$d])) $under30++;
                if (isset($mis_map[$emp.'|'.$d])) $breakMis++;
            }
            $summary[] = [
                'Employee'=>$emp,
                'DaysWorked'=>$daysWorked,
                '>11hr_Days'=>$over11,
                '<30min_Break_Days'=>$under30,
                'Break_Mismatch_Days'=>$breakMis
            ];
        }
        usort($summary, fn($a,$b)=>strcmp($a['Employee'],$b['Employee']));

        // Build Excel
        $file_path = $dir . '/timecard_checks_' . time() . '.xlsx';
        $this->to_excel($w4, $w11, $bu30, $all_breaks, $summary, $file_path);
        $file_url = trailingslashit($baseurl) . basename($file_path);

        // Cleanup temp(s) optionally
        // @unlink($tmp_tc); @unlink($tmp_w1); @unlink($tmp_w2);

        // Redirect back with link
        $redirect = add_query_arg(['timecard_checks_result' => $file_url], wp_get_referer());
        wp_safe_redirect($redirect);
        exit;
    }
}

new WP_Timecard_Checks();

<?php
/*
Plugin Name: نظام الشهادات الذكية
Version: 17.0
Author: Mohamed Khalifa
Author URI: https://mohamedkhalifa.netlify.app/
*/

if (!defined('ABSPATH')) exit;

function mg_register_certificate_content() {
    register_post_type('certificate', [
        'labels' => [
            'name' => 'الشهادات',
            'singular_name' => 'شهادة',
            'add_new_item' => 'إضافة شهادة'
        ],
        'public' => true,
        'publicly_queryable' => true,
        'has_archive' => false,
        'rewrite' => [
            'slug' => 'certificate',
            'with_front' => false
        ],
        'supports' => ['title'],
    ]);

    register_taxonomy('certificate_category', 'certificate', [
        'label' => 'تصنيفات الشهادات',
        'hierarchical' => true,
        'show_admin_column' => true
    ]);
}

add_action('init', 'mg_register_certificate_content');

register_activation_hook(__FILE__, function(){
    mg_register_certificate_content();
    flush_rewrite_rules();
});

register_deactivation_hook(__FILE__, function(){
    flush_rewrite_rules();
});

add_action('wp_enqueue_scripts', function () {
    if (is_singular('certificate')) {
        wp_enqueue_script('html2canvas','https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js',[],null,true);
        wp_enqueue_script('jspdf','https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js',[],null,true);
    }
});

add_action('wp_head', function(){
    if (!is_singular('certificate')) return;
    echo '<style>
    /* Prevent certificate page title from overlapping the site logo in some themes */
    .single-certificate .entry-title,
    .single-certificate .page-title,
    .single-certificate .post-title,
    .single-certificate .elementor-heading-title{
        margin-top:90px !important;
        display:block;
        position:relative;
        z-index:1;
    }
    @media (max-width: 768px){
        .single-certificate .entry-title,
        .single-certificate .page-title,
        .single-certificate .post-title,
        .single-certificate .elementor-heading-title{
            margin-top:65px !important;
        }
    }
    </style>';
});

function mg_serial(){
    return 'MG-'.date('Y').'-'.wp_rand(1000,9999);
}

function mg_normalize_student_name($name){
    $name = trim((string) $name);
    $name = preg_replace('/\s+/u', ' ', $name);
    return function_exists('mb_strtolower') ? mb_strtolower($name, 'UTF-8') : strtolower($name);
}

add_action('save_post', function($id){
    if(get_post_type($id)!='certificate') return;
    if (defined('DOING_AUTOSAVE') && DOING_AUTOSAVE) return;
    if (wp_is_post_revision($id)) return;

    if(!get_post_meta($id,'serial',true)){
        update_post_meta($id,'serial',mg_serial());
    }

    if (array_key_exists('student', $_POST)) {
        $student = sanitize_text_field($_POST['student']);
        update_post_meta($id,'student',$student);
        update_post_meta($id,'student_key',mg_normalize_student_name($student));
    }
    if (array_key_exists('course', $_POST)) {
        update_post_meta($id,'course',sanitize_text_field($_POST['course']));
    }
    if (array_key_exists('date', $_POST)) {
        update_post_meta($id,'date',sanitize_text_field($_POST['date']));
    }
    if (array_key_exists('img', $_POST)) {
        update_post_meta($id,'img',esc_url($_POST['img']));
    }
});

function mg_normalize_import_header($header){
    $header = trim((string) $header);
    $header = preg_replace('/^\xEF\xBB\xBF/', '', $header);
    $header = function_exists('mb_strtolower') ? mb_strtolower($header, 'UTF-8') : strtolower($header);
    $header = preg_replace('/[\s\-_]+/u', '', $header);

    $map = [
        'student' => 'student',
        'name' => 'student',
        'studentname' => 'student',
        'اسم' => 'student',
        'اسمطالب' => 'student',
        'اسمالطالب' => 'student',

        'course' => 'course',
        'coursename' => 'course',
        'اسمالدورة' => 'course',
        'الدورة' => 'course',

        'date' => 'date',
        'issuedate' => 'date',
        'التاريخ' => 'date',
        'تاريخ' => 'date',

        'img' => 'img',
        'image' => 'img',
        'imageurl' => 'img',
        'photo' => 'img',
        'url' => 'img',
        'رابطالصورة' => 'img',
        'الصورة' => 'img',

        'serial' => 'serial',
        'certificatenumber' => 'serial',
        'number' => 'serial',
        'رقمالشهادة' => 'serial',

        'title' => 'title',
        'عنوان' => 'title',
    ];

    return $map[$header] ?? '';
}

function mg_parse_csv_rows($file){
    $rows = [];
    $fp = fopen($file, 'r');
    if (!$fp) return $rows;

    $firstLine = fgets($fp);
    if ($firstLine === false) {
        fclose($fp);
        return $rows;
    }

    $commaCount = substr_count($firstLine, ',');
    $semiCount = substr_count($firstLine, ';');
    $delimiter = $semiCount > $commaCount ? ';' : ',';
    rewind($fp);

    while (($row = fgetcsv($fp, 0, $delimiter)) !== false) {
        if (count($row) === 1 && trim((string) $row[0]) === '') continue;
        $rows[] = $row;
    }

    fclose($fp);
    return $rows;
}

function mg_excel_col_index($ref){
    $letters = preg_replace('/\d+/', '', strtoupper((string) $ref));
    $index = 0;
    for ($i = 0; $i < strlen($letters); $i++) {
        $index = $index * 26 + (ord($letters[$i]) - 64);
    }
    return max(0, $index - 1);
}

function mg_parse_xlsx_rows($file){
    $rows = [];
    if (!class_exists('ZipArchive')) return $rows;

    $zip = new ZipArchive();
    if ($zip->open($file) !== true) return $rows;

    $sharedStrings = [];
    $sharedXml = $zip->getFromName('xl/sharedStrings.xml');
    if ($sharedXml) {
        $shared = @simplexml_load_string($sharedXml);
        if ($shared && isset($shared->si)) {
            foreach ($shared->si as $si) {
                $text = '';
                if (isset($si->t)) {
                    $text = (string) $si->t;
                } elseif (isset($si->r)) {
                    foreach ($si->r as $run) {
                        $text .= (string) $run->t;
                    }
                }
                $sharedStrings[] = $text;
            }
        }
    }

    $sheetPath = 'xl/worksheets/sheet1.xml';
    $workbookXml = $zip->getFromName('xl/workbook.xml');
    $relsXml = $zip->getFromName('xl/_rels/workbook.xml.rels');
    if ($workbookXml && $relsXml) {
        $workbook = @simplexml_load_string($workbookXml);
        $rels = @simplexml_load_string($relsXml);
        if ($workbook && $rels) {
            $rid = '';
            $sheets = $workbook->sheets;
            if (isset($sheets->sheet[0])) {
                $attrs = $sheets->sheet[0]->attributes('http://schemas.openxmlformats.org/officeDocument/2006/relationships');
                $rid = (string) ($attrs['id'] ?? '');
            }
            if ($rid !== '') {
                foreach ($rels->Relationship as $rel) {
                    if ((string) $rel['Id'] === $rid) {
                        $target = (string) $rel['Target'];
                        if ($target !== '') {
                            $sheetPath = 'xl/' . ltrim($target, '/');
                        }
                        break;
                    }
                }
            }
        }
    }

    $sheetXml = $zip->getFromName($sheetPath);
    if (!$sheetXml) {
        $zip->close();
        return $rows;
    }

    $sheet = @simplexml_load_string($sheetXml);
    if (!$sheet || !isset($sheet->sheetData->row)) {
        $zip->close();
        return $rows;
    }

    foreach ($sheet->sheetData->row as $rowNode) {
        $currentRow = [];
        foreach ($rowNode->c as $cell) {
            $ref = (string) $cell['r'];
            $idx = mg_excel_col_index($ref);
            $type = (string) $cell['t'];
            $val = '';

            if ($type === 's') {
                $sharedIndex = (int) ($cell->v ?? -1);
                $val = $sharedStrings[$sharedIndex] ?? '';
            } elseif ($type === 'inlineStr' && isset($cell->is->t)) {
                $val = (string) $cell->is->t;
            } else {
                $val = isset($cell->v) ? (string) $cell->v : '';
            }

            $currentRow[$idx] = $val;
        }

        if (!$currentRow) continue;
        ksort($currentRow);
        $maxIndex = max(array_keys($currentRow));
        $normalized = [];
        for ($i = 0; $i <= $maxIndex; $i++) {
            $normalized[] = $currentRow[$i] ?? '';
        }
        $rows[] = $normalized;
    }

    $zip->close();
    return $rows;
}

function mg_normalize_import_date($rawDate){
    $rawDate = trim((string) $rawDate);
    if ($rawDate === '') return '';

    if (is_numeric($rawDate)) {
        $days = (int) $rawDate;
        if ($days > 20000) {
            $timestamp = ($days - 25569) * DAY_IN_SECONDS;
            return gmdate('Y-m-d', $timestamp);
        }
    }

    $timestamp = strtotime(str_replace('/', '-', $rawDate));
    if ($timestamp) {
        return gmdate('Y-m-d', $timestamp);
    }

    return $rawDate;
}

function mg_parse_import_file_rows($file, $ext){
    if ($ext === 'csv') return mg_parse_csv_rows($file);
    if ($ext === 'xlsx') return mg_parse_xlsx_rows($file);
    return [];
}

function mg_certificate_exists_by_student($student){
    $studentKey = mg_normalize_student_name($student);

    $existingByKey = get_posts([
        'post_type' => 'certificate',
        'post_status' => 'any',
        'posts_per_page' => 1,
        'fields' => 'ids',
        'meta_query' => [
            [
                'key' => 'student_key',
                'value' => $studentKey,
                'compare' => '='
            ]
        ]
    ]);
    if (!empty($existingByKey)) return true;

    $existing = get_posts([
        'post_type' => 'certificate',
        'post_status' => 'any',
        'posts_per_page' => 1,
        'fields' => 'ids',
        'meta_query' => [
            [
                'key' => 'student',
                'value' => sanitize_text_field($student),
                'compare' => '='
            ]
        ]
    ]);

    return !empty($existing);
}

add_action('admin_menu', function(){
    add_submenu_page(
        'edit.php?post_type=certificate',
        'استيراد الشهادات',
        'استيراد من Excel',
        'edit_posts',
        'mg-certificate-import',
        'mg_render_certificate_import_page'
    );
});

add_action('admin_post_mg_download_import_template', function(){
    if (!current_user_can('edit_posts')) {
        wp_die('غير مصرح.');
    }

    check_admin_referer('mg_download_import_template_nonce');

    nocache_headers();
    header('Content-Type: text/csv; charset=UTF-8');
    header('Content-Disposition: attachment; filename="certificate-import-template.csv"');

    $out = fopen('php://output', 'w');
    if (!$out) {
        exit;
    }

    // UTF-8 BOM for better Arabic display in Excel.
    fwrite($out, "\xEF\xBB\xBF");

    fputcsv($out, ['student', 'course', 'date', 'img', 'serial', 'title']);
    fputcsv($out, ['احمد محمد', 'دورة الزراعة العضوية', '2026-04-08', 'https://example.com/certificate.jpg', 'MG-2026-1001', 'شهادة - احمد محمد']);
    fputcsv($out, ['سارة علي', 'دورة التسويق', '2026-04-08', '', '', '']);

    fclose($out);
    exit;
});

function mg_render_certificate_import_page(){
    if (!current_user_can('edit_posts')) return;

    $notice = get_transient('mg_cert_import_notice');
    if ($notice) {
        delete_transient('mg_cert_import_notice');
        $class = !empty($notice['ok']) ? 'notice notice-success' : 'notice notice-error';
        echo '<div class="' . esc_attr($class) . '"><p>' . esc_html($notice['message']) . '</p></div>';
    }

    echo '<div class="wrap" dir="rtl">';
    echo '<h1>استيراد جماعي للشهادات</h1>';
    echo '<p>ارفع ملف Excel أو CSV ليتم إنشاء الشهادات تلقائيًا. الأعمدة المدعومة: <strong>student</strong> أو <strong>اسم الطالب</strong> (إجباري)، <strong>course</strong>، <strong>date</strong>، <strong>img</strong>، <strong>serial</strong>، <strong>title</strong>.</p>';
    echo '<p><strong>مهم:</strong> يمكنك أيضًا رفع ملف يحتوي على عمود واحد فيه الأسماء فقط بدون عناوين أعمدة، وسيتم الاستيراد تلقائيًا.</p>';
    echo '<p><strong>الوضع التلقائي:</strong> إذا لم تكن هناك عناوين أعمدة، سيتم اعتبار الأعمدة بالترتيب التالي: الاسم، الدورة، التاريخ، رابط الصورة، رقم الشهادة، العنوان.</p>';
    echo '<p>الصيغ المدعومة: <strong>.xlsx</strong> و <strong>.csv</strong>.</p>';
    $templateUrl = wp_nonce_url(admin_url('admin-post.php?action=mg_download_import_template'), 'mg_download_import_template_nonce');
    echo '<p style="margin:10px 0 18px"><a href="' . esc_url($templateUrl) . '" class="button button-secondary">تحميل نموذج CSV جاهز (Excel)</a></p>';
    echo '<form method="post" action="' . esc_url(admin_url('admin-post.php')) . '" enctype="multipart/form-data" style="margin-top:20px;max-width:680px">';
    wp_nonce_field('mg_import_certificates_nonce');
    echo '<input type="hidden" name="action" value="mg_import_certificates">';
    echo '<input type="file" name="mg_import_file" accept=".xlsx,.csv" required style="display:block;margin-bottom:14px">';
    echo '<h3 style="margin:18px 0 10px">إعدادات تلقائية (اختيارية)</h3>';
    echo '<input type="text" name="mg_default_course" placeholder="اسم الدورة الافتراضي" style="width:100%;max-width:520px;margin-bottom:8px">';
    echo '<input type="date" name="mg_default_date" style="width:100%;max-width:520px;margin-bottom:8px">';
    echo '<input type="url" name="mg_default_img" placeholder="رابط صورة الشهادة الافتراضي" style="width:100%;max-width:520px;margin-bottom:8px">';
    echo '<p style="margin:8px 0 14px;color:#166534"><strong>منع التكرار مفعل تلقائيًا:</strong> لن يتم إنشاء شهادة لنفس الاسم مرة أخرى عند إعادة رفع الملف.</p>';
    submit_button('بدء الاستيراد');
    echo '</form>';
    echo '</div>';
}

add_action('admin_post_mg_import_certificates', function(){
    if (!current_user_can('edit_posts')) {
        wp_die('غير مصرح.');
    }

    check_admin_referer('mg_import_certificates_nonce');

    if (empty($_FILES['mg_import_file']['name']) || !is_uploaded_file($_FILES['mg_import_file']['tmp_name'])) {
        set_transient('mg_cert_import_notice', ['ok' => false, 'message' => 'يرجى اختيار ملف صالح للاستيراد.'], 60);
        wp_safe_redirect(admin_url('edit.php?post_type=certificate&page=mg-certificate-import'));
        exit;
    }

    require_once ABSPATH . 'wp-admin/includes/file.php';
    $upload = wp_handle_upload($_FILES['mg_import_file'], ['test_form' => false]);

    if (isset($upload['error'])) {
        set_transient('mg_cert_import_notice', ['ok' => false, 'message' => 'فشل رفع الملف: ' . $upload['error']], 60);
        wp_safe_redirect(admin_url('edit.php?post_type=certificate&page=mg-certificate-import'));
        exit;
    }

    $file = $upload['file'];
    $ext = strtolower(pathinfo($file, PATHINFO_EXTENSION));
    $rows = mg_parse_import_file_rows($file, $ext);
    $defaultCourse = sanitize_text_field($_POST['mg_default_course'] ?? '');
    $defaultDate = mg_normalize_import_date($_POST['mg_default_date'] ?? '');
    $defaultImg = esc_url_raw(trim((string) ($_POST['mg_default_img'] ?? '')));

    if ($defaultDate === '') {
        $defaultDate = current_time('Y-m-d');
    }

    if (count($rows) < 1) {
        @unlink($file);
        set_transient('mg_cert_import_notice', ['ok' => false, 'message' => 'الملف لا يحتوي على بيانات كافية للاستيراد.'], 60);
        wp_safe_redirect(admin_url('edit.php?post_type=certificate&page=mg-certificate-import'));
        exit;
    }

    $headers = $rows[0];
    $colMap = [];
    $dataStart = 1;
    $namesOnlyMode = false;

    foreach ($headers as $i => $header) {
        $key = mg_normalize_import_header($header);
        if ($key !== '') {
            $colMap[$key] = $i;
        }
    }

    if (!isset($colMap['student'])) {
        $firstRowValues = array_values(array_filter(array_map('trim', array_map('strval', $headers)), function($v){
            return $v !== '';
        }));

        if (count($firstRowValues) >= 1) {
            // Automatic positional mode for files without headers.
            $colMap['student'] = 0;
            if (count($firstRowValues) >= 2) $colMap['course'] = 1;
            if (count($firstRowValues) >= 3) $colMap['date'] = 2;
            if (count($firstRowValues) >= 4) $colMap['img'] = 3;
            if (count($firstRowValues) >= 5) $colMap['serial'] = 4;
            if (count($firstRowValues) >= 6) $colMap['title'] = 5;
            $dataStart = 0;
            $namesOnlyMode = count($firstRowValues) === 1;
        } else {
            @unlink($file);
            set_transient('mg_cert_import_notice', ['ok' => false, 'message' => 'تعذر قراءة الملف. تأكد أن الملف يحتوي على أسماء أو عناوين أعمدة صحيحة.'], 60);
            wp_safe_redirect(admin_url('edit.php?post_type=certificate&page=mg-certificate-import'));
            exit;
        }
    }

    $created = 0;
    $skipped = 0;
    $duplicates = 0;

    for ($r = $dataStart; $r < count($rows); $r++) {
        $row = $rows[$r];
        $student = trim((string) ($row[$colMap['student']] ?? ''));
        if ($student === '') {
            $skipped++;
            continue;
        }

        if (mg_certificate_exists_by_student($student)) {
            $duplicates++;
            continue;
        }

        $course = trim((string) ($row[$colMap['course']] ?? ''));
        $date = mg_normalize_import_date($row[$colMap['date']] ?? '');
        $img = esc_url_raw(trim((string) ($row[$colMap['img']] ?? '')));
        $serial = trim((string) ($row[$colMap['serial']] ?? ''));
        $title = trim((string) ($row[$colMap['title']] ?? ''));
        if ($title === '') {
            $title = 'شهادة - ' . $student;
        }
        if ($course === '') {
            $course = $defaultCourse;
        }
        if ($date === '') {
            $date = $defaultDate;
        }
        if ($img === '') {
            $img = $defaultImg;
        }

        $postId = wp_insert_post([
            'post_type' => 'certificate',
            'post_status' => 'publish',
            'post_title' => wp_strip_all_tags($title)
        ], true);

        if (is_wp_error($postId) || !$postId) {
            $skipped++;
            continue;
        }

        $studentSanitized = sanitize_text_field($student);
        update_post_meta($postId, 'student', $studentSanitized);
        update_post_meta($postId, 'student_key', mg_normalize_student_name($studentSanitized));
        update_post_meta($postId, 'course', sanitize_text_field($course));
        update_post_meta($postId, 'date', sanitize_text_field($date));
        update_post_meta($postId, 'img', $img);

        if ($serial !== '') {
            update_post_meta($postId, 'serial', sanitize_text_field($serial));
        }

        $created++;
    }

    @unlink($file);
    $message = 'تم الاستيراد بنجاح. تم إنشاء ' . $created . ' شهادة.';
    if ($skipped > 0) {
        $message .= ' وتم تجاهل ' . $skipped . ' صف.';
    }
    if ($duplicates > 0) {
        $message .= ' وتم تخطي ' . $duplicates . ' اسم مكرر.';
    }
    if ($namesOnlyMode) {
        $message .= ' (تم اكتشاف وضع: أسماء فقط).';
    } else {
        $message .= ' (تمت قراءة الملف تلقائيًا).';
    }

    set_transient('mg_cert_import_notice', ['ok' => true, 'message' => $message], 60);
    wp_safe_redirect(admin_url('edit.php?post_type=certificate&page=mg-certificate-import'));
    exit;
});

add_action('add_meta_boxes',function(){
add_meta_box('m','بيانات الشهادة',function($p){

$s=get_post_meta($p->ID,'student',true);
$c=get_post_meta($p->ID,'course',true);
$d=get_post_meta($p->ID,'date',true);
$img=get_post_meta($p->ID,'img',true);
$serial=get_post_meta($p->ID,'serial',true);
?>

<label>اسم الطالب</label>
<input name="student" value="<?php echo esc_attr($s);?>" style="width:100%"><br><br>

<label>اسم الدورة</label>
<input name="course" value="<?php echo esc_attr($c);?>" style="width:100%"><br><br>

<label>التاريخ</label>
<input type="date" name="date" value="<?php echo esc_attr($d);?>" style="width:100%"><br><br>

<label>رقم الشهادة</label>
<input value="<?php echo esc_attr($serial);?>" readonly style="width:100%;background:#eee"><br><br>

<label>ارفع الشهادة أو الصورة</label>
<input name="img" id="img" value="<?php echo esc_attr($img);?>" style="width:80%">
<button id="u">رفع</button>

<script>
jQuery(function($){
$('#u').click(function(e){
e.preventDefault();
var f=wp.media({multiple:false});
f.on('select',()=>$('#img').val(f.state().get('selection').first().toJSON().url));
f.open();
});
});
</script>

<?php
});
});

add_filter('the_content',function($c){

if(!is_singular('certificate')||!in_the_loop()) return $c;

global $post;

$s=get_post_meta($post->ID,'student',true);
$course=get_post_meta($post->ID,'course',true);
$d=get_post_meta($post->ID,'date',true);
$serial=get_post_meta($post->ID,'serial',true);
$img=get_post_meta($post->ID,'img',true);
$url=get_permalink();
$pdf_filename=sanitize_file_name('certificate-'.$serial.'.pdf');
$safe_student=esc_html($s);
$safe_course=esc_html($course);
$safe_date=esc_html($d);
$safe_serial=esc_html($serial);
$safe_img=esc_url($img);
$safe_url=esc_url($url);

$html='
<style>
.cert-page-wrap{font-family:Cairo, sans-serif;position:relative;max-width:1100px;margin:30px auto;padding:18px;overflow:hidden;border-radius:24px;background:linear-gradient(125deg,#f6fbff 0%,#edf7ff 45%,#f9fafb 100%);box-shadow:0 20px 40px rgba(15,23,42,.08);}
.cert-page-wrap:before{content:"";position:absolute;top:-120px;right:-90px;width:310px;height:310px;border-radius:50%;background:radial-gradient(circle,#1e90ff1f 0%,#1e90ff00 70%);pointer-events:none;}
.cert-page-wrap:after{content:"";position:absolute;bottom:-140px;left:-110px;width:340px;height:340px;border-radius:50%;background:radial-gradient(circle,#22c55e1a 0%,#22c55e00 70%);pointer-events:none;}
.cert-grid{position:relative;z-index:1;display:grid;grid-template-columns:1fr 320px;gap:22px;align-items:start;}
.cert-main-card{background:#ffffffd9;border:1px solid #e5edf6;backdrop-filter:blur(4px);padding:18px;border-radius:20px;box-shadow:0 10px 26px rgba(15,23,42,.08);}
.cert-headline{margin:0 0 14px;text-align:right;color:#0f172a;font-size:clamp(20px,2.8vw,32px);font-weight:800;letter-spacing:.2px;}
.cert-sub{margin:0 0 18px;color:#475569;font-size:14px;text-align:right;}
.cert-area{border-radius:16px;overflow:hidden;background:#f8fafc;border:1px solid #e2e8f0;}
.cert-image{display:block;width:100%;height:auto;}
.cert-empty{padding:50px 18px;text-align:center;color:#64748b;font-size:16px;}
.cert-side{display:flex;flex-direction:column;gap:14px;}
.cert-info-card{background:#ffffffd9;border:1px solid #e5edf6;padding:16px;border-radius:16px;box-shadow:0 8px 20px rgba(15,23,42,.06);}
.cert-label{margin:0 0 6px;color:#64748b;font-size:12px;font-weight:700;}
.cert-value{margin:0;color:#0f172a;font-size:15px;font-weight:700;line-height:1.5;word-break:break-word;}
.cert-qr-wrap{background:#ffffffd9;border:1px solid #e5edf6;padding:14px;border-radius:16px;text-align:center;box-shadow:0 8px 20px rgba(15,23,42,.06);}
.cert-qr-title{margin:0 0 8px;font-size:13px;color:#334155;font-weight:700;}
.cert-qr{width:130px;height:130px;display:block;margin:0 auto;background:#fff;padding:6px;border-radius:10px;border:1px solid #e2e8f0;}
.cert-actions{position:relative;z-index:1;display:flex;justify-content:center;margin-top:20px;}
.btn-download{background:linear-gradient(135deg,#0ea5e9 0%,#2563eb 100%);color:#fff;border:none;padding:12px 26px;border-radius:12px;cursor:pointer;font-size:15px;font-weight:700;box-shadow:0 10px 18px rgba(37,99,235,.25);transition:transform .2s ease,box-shadow .2s ease;}
.btn-download:hover{transform:translateY(-1px);box-shadow:0 14px 24px rgba(37,99,235,.3);}
.btn-download:active{transform:translateY(0);}
@media (max-width: 920px){
    .cert-grid{grid-template-columns:1fr;}
    .cert-headline,.cert-sub{text-align:center;}
}
@media (max-width: 640px){
    .cert-page-wrap{margin:18px auto;padding:12px;border-radius:18px;}
    .cert-main-card,.cert-info-card,.cert-qr-wrap{border-radius:14px;padding:12px;}
    .btn-download{width:100%;max-width:340px;}
}
</style>

<div class="cert-page-wrap" dir="rtl">
    <div class="cert-grid">
        <div class="cert-main-card">
            <h1 class="cert-headline">الشهادة الرقمية المعتمدة</h1>
            <p class="cert-sub">يمكنك عرض بيانات الشهادة والتحقق منها ثم تحميل نسخة PDF بجودة عالية.</p>
            <div class="cert-area" id="cert-area">';

if($img){
$html.='<img src="'.$safe_img.'" class="cert-image" alt="صورة الشهادة">';
}else{
$html.='<div class="cert-empty">لا توجد صورة للشهادة حتى الآن.</div>';
}

$html.='      </div>
        </div>

        <div class="cert-side">
            <div class="cert-info-card">
                <p class="cert-label">اسم الطالب</p>
                <p class="cert-value">'.$safe_student.'</p>
            </div>

            <div class="cert-info-card">
                <p class="cert-label">اسم الدورة</p>
                <p class="cert-value">'.$safe_course.'</p>
            </div>

            <div class="cert-info-card">
                <p class="cert-label">التاريخ</p>
                <p class="cert-value">'.$safe_date.'</p>
            </div>

            <div class="cert-info-card">
                <p class="cert-label">رقم الشهادة</p>
                <p class="cert-value">'.$safe_serial.'</p>
            </div>

            <div class="cert-qr-wrap">
                <p class="cert-qr-title">تحقق سريع عبر QR</p>
                <img src="https://api.qrserver.com/v1/create-qr-code/?size=220x220&data='.$safe_url.'" class="cert-qr" alt="QR التحقق من الشهادة">
            </div>
        </div>
    </div>

    <div class="cert-actions">
        <button class="btn-download" onclick="downloadPDF()">تحميل الشهادة PDF</button>
    </div>
</div>

<script>
function downloadPDF(){
const { jsPDF } = window.jspdf;
const certImage = document.querySelector("#cert-area .cert-image");

if(!certImage){
alert("لا توجد صورة شهادة متاحة للتنزيل.");
return;
}

const tempImg = new Image();
tempImg.onload = function(){
const isLandscape = tempImg.naturalWidth >= tempImg.naturalHeight;
const pdf = new jsPDF({
orientation: isLandscape ? "landscape" : "portrait",
unit: "mm",
format: "a4"
});

const pageW = pdf.internal.pageSize.getWidth();
const pageH = pdf.internal.pageSize.getHeight();
const margin = 8;
const maxW = pageW - (margin * 2);
const maxH = pageH - (margin * 2);
const ratio = Math.min(maxW / tempImg.naturalWidth, maxH / tempImg.naturalHeight);
const imgW = tempImg.naturalWidth * ratio;
const imgH = tempImg.naturalHeight * ratio;
const x = (pageW - imgW) / 2;
const y = (pageH - imgH) / 2;

const canvas = document.createElement("canvas");
canvas.width = tempImg.naturalWidth;
canvas.height = tempImg.naturalHeight;
const ctx = canvas.getContext("2d");
ctx.drawImage(tempImg, 0, 0);

const imgData = canvas.toDataURL("image/jpeg", 0.98);
pdf.addImage(imgData, "JPEG", x, y, imgW, imgH, undefined, "FAST");
pdf.save('.wp_json_encode($pdf_filename).');
};

tempImg.onerror = function(){
alert("تعذر تحميل صورة الشهادة. تأكد أن الصورة متاحة بشكل صحيح.");
};

tempImg.src = certImage.src;
}
</script>
';

return $html;

});

add_shortcode('certificate_search', function(){

ob_start(); ?>

<style>
.cert-search-shell{font-family:Cairo,sans-serif;max-width:760px;margin:34px auto;padding:16px;}
.cert-search-box{position:relative;background:linear-gradient(145deg,#f8fbff 0%,#eef6ff 60%,#f6f7fb 100%);border:1px solid #dce8f8;border-radius:24px;padding:26px;box-shadow:0 20px 45px rgba(15,23,42,.10);overflow:hidden;}
.cert-search-box:before{content:"";position:absolute;top:-90px;left:-90px;width:220px;height:220px;border-radius:50%;background:radial-gradient(circle,#38bdf81f 0%,#38bdf800 70%);pointer-events:none;}
.cert-search-box:after{content:"";position:absolute;bottom:-120px;right:-80px;width:260px;height:260px;border-radius:50%;background:radial-gradient(circle,#22c55e1c 0%,#22c55e00 70%);pointer-events:none;}
.cert-search-header{position:relative;z-index:1;text-align:center;margin-bottom:18px;}
.cert-search-icon{font-size:34px;line-height:1;margin-bottom:6px;display:block;}
.cert-search-title{margin:0;color:#0f172a;font-size:clamp(24px,3vw,34px);font-weight:800;}
.cert-search-sub{margin:8px 0 0;color:#475569;font-size:14px;}
.cert-search-form{position:relative;z-index:1;display:flex;gap:10px;align-items:center;}
.search-input{flex:1;width:100%;padding:13px 16px;border:1px solid #cbd5e1;border-radius:12px;background:#fff;color:#0f172a;font-size:15px;outline:none;transition:border-color .2s ease,box-shadow .2s ease;}
.search-input:focus{border-color:#0ea5e9;box-shadow:0 0 0 4px rgba(14,165,233,.15);}
.search-btn{border:none;background:linear-gradient(135deg,#0ea5e9 0%,#2563eb 100%);color:#fff;padding:13px 22px;border-radius:12px;cursor:pointer;font-size:15px;font-weight:700;box-shadow:0 12px 24px rgba(37,99,235,.26);transition:transform .2s ease,box-shadow .2s ease;}
.search-btn:hover{transform:translateY(-1px);box-shadow:0 16px 28px rgba(37,99,235,.34);}
.search-btn:active{transform:translateY(0);}
.cert-result{position:relative;z-index:1;margin-top:18px;text-align:center;}
.result-success{display:inline-block;padding:10px 14px;border-radius:999px;background:#ecfdf5;border:1px solid #86efac;color:#166534;font-weight:800;font-size:18px;}
.result-error{display:inline-block;padding:10px 14px;border-radius:999px;background:#fef2f2;border:1px solid #fca5a5;color:#b91c1c;font-weight:800;font-size:18px;}
.cert-link-wrap{margin-top:16px;}
.cert-view-btn{display:inline-block;text-decoration:none;background:linear-gradient(135deg,#0ea5e9 0%,#2563eb 100%);color:#fff;padding:13px 28px;border-radius:12px;font-size:26px;font-weight:700;line-height:1.2;box-shadow:0 10px 22px rgba(37,99,235,.28);transition:transform .2s ease,box-shadow .2s ease;}
.cert-view-btn:hover{transform:translateY(-1px);box-shadow:0 16px 30px rgba(37,99,235,.36);}
@media (max-width: 640px){
    .cert-search-box{padding:18px;border-radius:18px;}
    .cert-search-form{flex-direction:column;}
    .search-btn{width:100%;}
    .cert-view-btn{font-size:22px;width:100%;}
}
</style>

<div class="cert-search-shell" dir="rtl">
<div class="cert-search-box">
<div class="cert-search-header">
<span class="cert-search-icon">🔍</span>
<h2 class="cert-search-title">التحقق من الشهادة</h2>
<p class="cert-search-sub">اكتب اسم الطالب أو رقم الشهادة للتأكد من صحة الاعتماد خلال ثوانٍ.</p>
</div>

<form method="GET" class="cert-search-form">
<input class="search-input" name="search_cert" placeholder="ادخل الاسم أو رقم الشهادة" value="<?php echo esc_attr($_GET['search_cert'] ?? ''); ?>">
<button class="search-btn" type="submit">تحقق الآن</button>
</form>

<?php
if(!empty($_GET['search_cert'])){
$k=sanitize_text_field($_GET['search_cert']);
$q=new WP_Query([
'post_type'=>'certificate',
'meta_query'=>[
'relation'=>'OR',
['key'=>'student','value'=>$k,'compare'=>'LIKE'],
['key'=>'serial','value'=>$k,'compare'=>'LIKE']
]
]);

if($q->have_posts()){
while($q->have_posts()){
$q->the_post();
echo '<div class="cert-result">';
echo '<p class="result-success">✔ الشهادة صحيحة ومعتمدة</p>';
echo '<div class="cert-link-wrap"><a href="'.get_permalink().'" class="cert-view-btn">عرض الشهادة</a></div>';
echo '</div>';
}
}else{
echo '<div class="cert-result"><p class="result-error">❌ لا توجد شهادة مطابقة للبيانات المدخلة</p></div>';
}
wp_reset_postdata();
}
?>

</div>
</div>

<?php
return ob_get_clean();
});

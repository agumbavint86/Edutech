<?php
declare(strict_types=1);
/*
 * EduTech Creator Studio - API
 * No database needed: projects are stored as JSON files and uploads as plain files
 * inside the ./data folder (created automatically, protected by .htaccess).
 *
 * Optional settings: copy config.example.php to config.local.php (it is git-ignored).
 */
$cfg = ['max_upload_mb' => 25, 'ffmpeg_path' => ''];
if (is_file(__DIR__ . '/config.local.php')) {
    $local = require __DIR__ . '/config.local.php';
    if (is_array($local)) $cfg = array_merge($cfg, $local);
}
header('Content-Type: application/json; charset=utf-8');
header('X-Content-Type-Options: nosniff');

function out($data, int $code = 200): void {
    http_response_code($code);
    echo json_encode($data, JSON_UNESCAPED_UNICODE);
    exit;
}
function fail(string $msg, int $code = 400): void { out(['error' => $msg], $code); }
function validPid(?string $s): bool { return (bool)preg_match('/^[a-z0-9]{12}$/', (string)$s); }
function validAid(?string $s): bool { return (bool)preg_match('/^[a-f0-9]{16}$/', (string)$s); }
function body(): array { $j = json_decode((string)file_get_contents('php://input'), true); return is_array($j) ? $j : []; }

// ---- file storage ----
$root = __DIR__ . '/data';
$projDir = $root . '/projects';
$assetDir = $root . '/assets';
foreach ([$root, $projDir, $assetDir] as $d) { if (!is_dir($d)) @mkdir($d, 0755, true); }
if (!is_file($root . '/.htaccess')) @file_put_contents($root . '/.htaccess', "Require all denied\nDeny from all\n");
if (!is_file($root . '/index.html')) @file_put_contents($root . '/index.html', '');

function writeJson(string $path, array $data): bool {
    $tmp = $path . '.' . bin2hex(random_bytes(4)) . '.tmp';
    if (file_put_contents($tmp, json_encode($data, JSON_UNESCAPED_UNICODE), LOCK_EX) === false) return false;
    return @rename($tmp, $path);
}
function readJson(string $path): ?array {
    if (!is_file($path)) return null;
    $j = json_decode((string)file_get_contents($path), true);
    return is_array($j) ? $j : null;
}
function projPath(string $pid): string { global $projDir; return $projDir . '/' . $pid . '.json'; }
function findAsset(string $aid): ?array {
    global $assetDir;
    $hit = glob($assetDir . '/*/' . $aid . '.json');
    return $hit ? readJson($hit[0]) : null;
}
function removeProjectFiles(string $pid): void {
    global $assetDir;
    $dir = $assetDir . '/' . $pid;
    if (!is_dir($dir)) return;
    foreach (glob($dir . '/*') ?: [] as $f) @unlink($f);
    @rmdir($dir);
}

// Small summary used by the library page: counts plus just enough of slide 1 to draw a thumbnail.
function metaFrom(array $d): array {
    $slides = is_array($d['slides'] ?? null) ? $d['slides'] : [];
    $secs = is_array($d['sections'] ?? null) ? $d['sections'] : [];
    $words = 0;
    foreach ($secs as $x) $words += count(preg_split('/\s+/', trim((string)($x['say'] ?? '')), -1, PREG_SPLIT_NO_EMPTY));
    $first = null;
    if ($slides && is_array($slides[0])) {
        $f = $slides[0];
        $first = [
            'layout' => (string)($f['layout'] ?? 'bullets'),
            'title'  => mb_substr((string)($f['title'] ?? ''), 0, 120),
            'body'   => mb_substr((string)($f['body'] ?? ''), 0, 400),
            'lang'   => (string)($f['lang'] ?? 'bash'),
        ];
        if (isset($f['img']['id']) && validAid((string)$f['img']['id'])) {
            $first['img'] = ['id' => $f['img']['id'], 'pos' => ($f['img']['pos'] ?? 'right') === 'left' ? 'left' : 'right'];
            if (is_array($f['img']['crop'] ?? null)) $first['img']['crop'] = $f['img']['crop'];
            if (is_array($f['img']['box'] ?? null)) {
                $b = $f['img']['box'];
                $first['img']['box'] = ['x' => (float)($b['x'] ?? 0), 'y' => (float)($b['y'] ?? 0), 'w' => (float)($b['w'] ?? 40), 'h' => (float)($b['h'] ?? 60)];
            }
        }
    }
    return [
        'slides' => count($slides), 'sections' => count($secs), 'words' => $words,
        'theme' => (string)($d['theme'] ?? 'midnight'), 'font' => (string)($d['font'] ?? ''),
        'watermark' => !empty($d['watermark']), 'handle' => mb_substr((string)($d['handle'] ?? ''), 0, 60),
        'first' => $first,
    ];
}

$act = $_GET['a'] ?? '';
$writes = ['create', 'save', 'upload', 'delete', 'convert', 'duplicate', 'trash'];
if (in_array($act, $writes, true) && $_SERVER['REQUEST_METHOD'] !== 'POST') fail('Use POST.', 405);

try {
    // Optional server-side MP4 conversion (only where ffmpeg exists).
    if ($act === 'convert') {
        if (empty($cfg['ffmpeg_path'])) fail('Server conversion is not enabled on this host. Your WebM file is valid; convert it with HandBrake.', 501);
        $f = $_FILES['video'] ?? null;
        if (!$f || $f['error'] !== UPLOAD_ERR_OK) fail('No video received.');
        $tmp = sys_get_temp_dir() . '/' . bin2hex(random_bytes(8));
        $in = $tmp . '.webm'; $outFile = $tmp . '.mp4';
        if (!move_uploaded_file($f['tmp_name'], $in)) fail('Could not store video.', 500);
        $cmd = escapeshellarg($cfg['ffmpeg_path']) . ' -y -i ' . escapeshellarg($in)
             . ' -c:v libx264 -preset veryfast -pix_fmt yuv420p -c:a aac -movflags +faststart '
             . escapeshellarg($outFile) . ' 2>&1';
        exec($cmd, $log, $rc);
        @unlink($in);
        if ($rc !== 0 || !is_file($outFile)) { @unlink($outFile); fail('Conversion failed.', 500); }
        header('Content-Type: video/mp4');
        header('Content-Disposition: attachment; filename="video.mp4"');
        header('Content-Length: ' . filesize($outFile));
        readfile($outFile);
        @unlink($outFile);
        exit;
    }

    if (!is_writable($projDir) || !is_writable($assetDir)) {
        fail('The data folder is not writable. Give the web server write permission to the "data" folder (chmod 755 or 775).', 500);
    }

    if ($act === 'create') {
        $pid = bin2hex(random_bytes(6));
        $now = time();
        writeJson(projPath($pid), ['id' => $pid, 'title' => 'Untitled Project', 'created' => $now, 'updated' => $now, 'meta' => null, 'data' => new stdClass()]);
        out(['id' => $pid]);
    }

    if ($act === 'load') {
        $pid = $_GET['id'] ?? '';
        if (!validPid($pid)) fail('Bad project id.');
        $row = readJson(projPath($pid));
        if (!$row) fail('Project not found.', 404);
        out(['id' => $pid, 'data' => $row['data'] ?? new stdClass()]);
    }

    if ($act === 'save') {
        $in = body();
        $pid = $in['id'] ?? '';
        if (!validPid($pid) || !is_array($in['data'] ?? null)) fail('Bad request.');
        $row = readJson(projPath($pid));
        if (!$row) fail('Project not found.', 404);
        $json = json_encode($in['data'], JSON_UNESCAPED_UNICODE);
        if (strlen($json) > 2000000) fail('Project too large.', 413);
        $row['title'] = mb_substr((string)($in['data']['title'] ?? 'Untitled Project'), 0, 200);
        $row['data'] = $in['data'];
        $row['meta'] = metaFrom($in['data']);
        $row['updated'] = time();
        if (!writeJson(projPath($pid), $row)) fail('Could not write the project file.', 500);
        out(['ok' => 1]);
    }

    if ($act === 'upload') {
        $pid = $_POST['project_id'] ?? '';
        if (!validPid($pid)) fail('Bad project id.');
        if (!is_file(projPath($pid))) fail('Project not found.', 404);
        $f = $_FILES['file'] ?? null;
        if (!$f || $f['error'] !== UPLOAD_ERR_OK) fail('Upload failed. The file may exceed the host upload limit.');
        if ($f['size'] > $cfg['max_upload_mb'] * 1048576) fail('File too large.', 413);
        $mime = (new finfo(FILEINFO_MIME_TYPE))->file($f['tmp_name']);
        $ext = [
            'audio/mpeg' => 'mp3', 'audio/mp3' => 'mp3', 'audio/wav' => 'wav', 'audio/x-wav' => 'wav',
            'audio/mp4' => 'm4a', 'audio/x-m4a' => 'm4a', 'video/mp4' => 'm4a', 'audio/aac' => 'aac',
            'audio/ogg' => 'ogg', 'audio/webm' => 'webm', 'video/webm' => 'webm',
            'image/png' => 'png', 'image/jpeg' => 'jpg', 'image/webp' => 'webp', 'image/gif' => 'gif',
        ][$mime] ?? null;
        if ($ext === null) fail('Unsupported file type: ' . $mime);
        $kind = in_array($_POST['kind'] ?? '', ['music', 'image', 'narration'], true) ? $_POST['kind'] : 'section';
        $ref = preg_replace('/[^a-z0-9]/i', '', (string)($_POST['ref'] ?? ''));
        $aid = bin2hex(random_bytes(8));
        $dir = $assetDir . '/' . $pid;
        if (!is_dir($dir)) mkdir($dir, 0755, true);
        $fileName = $aid . '.' . $ext;
        if (!move_uploaded_file($f['tmp_name'], $dir . '/' . $fileName)) fail('Could not store file.', 500);
        $name = mb_substr(basename((string)$f['name']), 0, 200);
        writeJson($dir . '/' . $aid . '.json', ['id' => $aid, 'project_id' => $pid, 'kind' => $kind, 'ref' => $ref,
            'name' => $name, 'mime' => $mime, 'file' => $fileName, 'size' => (int)$f['size']]);
        out(['id' => $aid, 'name' => $name]);
    }

    if ($act === 'file') {
        $aid = $_GET['id'] ?? '';
        if (!validAid($aid)) fail('Bad asset id.');
        $a = findAsset($aid);
        if (!$a) fail('Not found.', 404);
        $p = $assetDir . '/' . $a['project_id'] . '/' . basename((string)$a['file']);
        if (!is_file($p)) fail('Missing file.', 404);
        header('Content-Type: ' . $a['mime']);
        header('Content-Length: ' . filesize($p));
        header('Cache-Control: private, max-age=86400');
        readfile($p);
        exit;
    }

    if ($act === 'delete') {
        $aid = body()['id'] ?? '';
        if (!validAid($aid)) fail('Bad asset id.');
        if ($a = findAsset($aid)) {
            $dir = $assetDir . '/' . $a['project_id'];
            @unlink($dir . '/' . basename((string)$a['file']));
            @unlink($dir . '/' . $aid . '.json');
        }
        out(['ok' => 1]);
    }

    if ($act === 'list') {
        $items = [];
        foreach (glob($projDir . '/*.json') ?: [] as $path) {
            $r = readJson($path);
            if (!$r || !validPid((string)($r['id'] ?? ''))) continue;
            $meta = $r['meta'] ?? null;
            if (!is_array($meta)) $meta = metaFrom(is_array($r['data'] ?? null) ? $r['data'] : []);
            $items[] = ['id' => $r['id'], 'title' => ($r['title'] ?? '') ?: 'Untitled Project',
                        'created' => $r['created'] ?? null, 'updated' => $r['updated'] ?? null, 'meta' => $meta];
        }
        usort($items, fn($a, $b) => ($b['updated'] ?? $b['created'] ?? 0) <=> ($a['updated'] ?? $a['created'] ?? 0));
        out(['projects' => array_slice($items, 0, 300)]);
    }

    if ($act === 'duplicate') {
        $src = body()['id'] ?? '';
        if (!validPid($src)) fail('Bad project id.');
        $row = readJson(projPath($src));
        if (!$row) fail('Project not found.', 404);
        $new = bin2hex(random_bytes(6));
        $json = json_encode($row['data'] ?? new stdClass(), JSON_UNESCAPED_UNICODE);
        // Copy every uploaded file to the new project and point the copied data at the new asset ids.
        foreach (glob($assetDir . '/' . $src . '/*.json') ?: [] as $mp) {
            $a = readJson($mp);
            if (!$a) continue;
            $from = $assetDir . '/' . $src . '/' . basename((string)$a['file']);
            if (!is_file($from)) continue;
            $dir = $assetDir . '/' . $new;
            if (!is_dir($dir)) mkdir($dir, 0755, true);
            $naid = bin2hex(random_bytes(8));
            $nf = $naid . '.' . pathinfo($from, PATHINFO_EXTENSION);
            if (!@copy($from, $dir . '/' . $nf)) continue;
            $a2 = $a; $a2['id'] = $naid; $a2['project_id'] = $new; $a2['file'] = $nf;
            writeJson($dir . '/' . $naid . '.json', $a2);
            $json = str_replace($a['id'], $naid, $json);
        }
        $data = json_decode($json, true);
        if (!is_array($data)) $data = [];
        $title = mb_substr('Copy of ' . (($row['title'] ?? '') ?: 'Untitled Project'), 0, 200);
        $data['title'] = $title;
        $data['pid'] = $new;
        $now = time();
        writeJson(projPath($new), ['id' => $new, 'title' => $title, 'created' => $now, 'updated' => $now, 'meta' => metaFrom($data), 'data' => $data]);
        out(['id' => $new, 'title' => $title]);
    }

    if ($act === 'trash') {
        $pid = body()['id'] ?? '';
        if (!validPid($pid)) fail('Bad project id.');
        removeProjectFiles($pid);
        @unlink(projPath($pid));
        out(['ok' => 1]);
    }

    if ($act === 'ping') {
        out(['storage' => 'files', 'writable' => is_writable($projDir) && is_writable($assetDir)]);
    }

    fail('Unknown action.', 404);
} catch (Throwable $e) {
    fail('Server error. Try again, or check the server error log.', 500);
}

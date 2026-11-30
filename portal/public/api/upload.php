<?php
// BTA OSG External Intake Portal: Bridge API - Upload Official Release PDF
// Endpoint: POST /api/upload.php
// Secured by: X-Bridge-Key header

declare(strict_types=1);

require_once __DIR__ . '/../../lib/bridge_auth.php';
require_once __DIR__ . '/../../lib/release_link.php';

header('Content-Type: application/json; charset=utf-8');

if ($_SERVER['REQUEST_METHOD'] !== 'POST') {
    http_response_code(405);
    echo json_encode(['success' => false, 'error' => 'Method not allowed. Use POST.'], JSON_UNESCAPED_SLASHES);
    exit;
}

require_bridge_auth();

$controlNumber = strtoupper(trim((string)($_POST['control_number'] ?? '')));
if ($controlNumber === '' || preg_match('/^[A-Z]{2,4}-\d{4}-\d{4,}-[A-Z0-9]{4}$/', $controlNumber) !== 1) {
    http_response_code(400);
    echo json_encode(['success' => false, 'error' => 'Invalid or missing control_number.'], JSON_UNESCAPED_SLASHES);
    exit;
}

if (!isset($_FILES['file']) || !is_array($_FILES['file']) || (int)($_FILES['file']['error'] ?? UPLOAD_ERR_NO_FILE) !== UPLOAD_ERR_OK) {
    http_response_code(400);
    echo json_encode(['success' => false, 'error' => 'Missing or failed PDF upload payload.'], JSON_UNESCAPED_SLASHES);
    exit;
}

$tmpPath = (string)($_FILES['file']['tmp_name'] ?? '');
$origName = (string)($_FILES['file']['name'] ?? 'document.pdf');
$size = (int)($_FILES['file']['size'] ?? 0);

if ($size <= 0 || $size > 15 * 1024 * 1024) {
    http_response_code(400);
    echo json_encode(['success' => false, 'error' => 'Uploaded file must be between 1 byte and 15 MB.'], JSON_UNESCAPED_SLASHES);
    exit;
}

if (strtolower(pathinfo($origName, PATHINFO_EXTENSION)) !== 'pdf') {
    http_response_code(400);
    echo json_encode(['success' => false, 'error' => 'Only PDF (.pdf) files are accepted.'], JSON_UNESCAPED_SLASHES);
    exit;
}

$fh = @fopen($tmpPath, 'rb');
$magic = $fh ? fread($fh, 5) : '';
if ($fh) {
    fclose($fh);
}
if ($magic !== '%PDF-') {
    http_response_code(400);
    echo json_encode(['success' => false, 'error' => 'Invalid file header: expected PDF signature.'], JSON_UNESCAPED_SLASHES);
    exit;
}

try {
    $pdo = get_db();
    $docStmt = $pdo->prepare('SELECT id FROM documents WHERE control_number = ?');
    $docStmt->execute([$controlNumber]);
    $doc = $docStmt->fetch();

    if (!$doc) {
        http_response_code(404);
        echo json_encode(['success' => false, 'error' => 'Document not found for control number ' . $controlNumber], JSON_UNESCAPED_SLASHES);
        exit;
    }

    $storageDir = realpath(__DIR__ . '/../../storage');
    if ($storageDir === false) {
        $storageBase = __DIR__ . '/../../storage';
        if (!is_dir($storageBase) && !@mkdir($storageBase, 0750, true)) {
            throw new RuntimeException('Unable to initialize portal storage folder.');
        }
        $storageDir = realpath($storageBase) ?: $storageBase;
    }
    $releasesDir = $storageDir . DIRECTORY_SEPARATOR . 'releases';
    if (!is_dir($releasesDir) && !@mkdir($releasesDir, 0750, true)) {
        throw new RuntimeException('Unable to initialize releases folder.');
    }

    $htaccessPath = $releasesDir . DIRECTORY_SEPARATOR . '.htaccess';
    if (!file_exists($htaccessPath)) {
        @file_put_contents($htaccessPath, "Require all denied\n");
    }

    $safePrefix = preg_replace('/[^A-Z0-9\-]/', '_', $controlNumber);
    foreach (glob($releasesDir . DIRECTORY_SEPARATOR . $safePrefix . '_*.pdf') ?: [] as $staleFile) {
        @unlink($staleFile);
    }

    $storedFile = $safePrefix . '_' . bin2hex(random_bytes(6)) . '.pdf';
    $destPath = $releasesDir . DIRECTORY_SEPARATOR . $storedFile;
    if (!@move_uploaded_file($tmpPath, $destPath) && !@copy($tmpPath, $destPath)) {
        throw new RuntimeException('Unable to store uploaded PDF.');
    }

    $sig = osg_sign_release_token($controlNumber, $storedFile);
    $releaseUrl = 'download.php?cn=' . rawurlencode($controlNumber) . '&f=' . rawurlencode($storedFile) . '&sig=' . $sig;

    $upd = $pdo->prepare('UPDATE documents SET release_url = ? WHERE id = ?');
    $upd->execute([$releaseUrl, (int)$doc['id']]);

    echo json_encode([
        'success' => true,
        'control_number' => $controlNumber,
        'release_url' => $releaseUrl
    ], JSON_UNESCAPED_SLASHES);
} catch (Throwable $ex) {
    http_response_code(500);
    error_log('[Bridge Upload Error] ' . $ex->getMessage());
    echo json_encode(['success' => false, 'error' => 'Failed to store uploaded release PDF.'], JSON_UNESCAPED_SLASHES);
}

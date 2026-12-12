<?php
// BTA OSG External Intake Portal: Bridge API - Upload Official Release PDF
// Endpoint: POST /api/upload.php
// Secured by: X-Bridge-Key header

declare(strict_types=1);

require_once __DIR__ . '/../../lib/bridge_auth.php';
require_once __DIR__ . '/../../lib/db.php';
require_once __DIR__ . '/../../lib/release_dispatch.php';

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
    $docStmt = $pdo->prepare('SELECT id, requester_email, COALESCE(requester_name, \'Requester\') AS requester_name, public_status, COALESCE(is_restricted, 0) AS is_restricted FROM documents WHERE control_number = ?');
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

    if ((int)($doc['is_restricted'] ?? 0) === 1) {
        http_response_code(409);
        echo json_encode(['success' => false, 'error' => 'Restricted or prohibited documents cannot be uploaded for public release.'], JSON_UNESCAPED_SLASHES);
        exit;
    }

    // Upload before the release step so the document has a PDF when it becomes
    // Ready for Release; delivery is queued only from that final status.
    if (!in_array($doc['public_status'], ['For Processing', 'Ready for Release'], true) ||
        !filter_var((string)$doc['requester_email'], FILTER_VALIDATE_EMAIL)) {
        http_response_code(409);
        echo json_encode(['success' => false, 'error' => 'Verified requester release is not available for this document.'], JSON_UNESCAPED_SLASHES);
        exit;
    }

    $storedFile = bin2hex(random_bytes(24)) . '.pdf';
    $destPath = $releasesDir . DIRECTORY_SEPARATOR . $storedFile;
    if (!@move_uploaded_file($tmpPath, $destPath) && !@copy($tmpPath, $destPath)) {
        throw new RuntimeException('Unable to store uploaded PDF.');
    }

    try {
        $pdo->beginTransaction();
        $lock = $pdo->prepare('SELECT id FROM documents WHERE id = ? AND public_status IN (\'For Processing\', \'Ready for Release\') AND COALESCE(is_restricted, 0) = 0 FOR UPDATE');
        $lock->execute([(int)$doc['id']]);
        if (!$lock->fetch()) throw new RuntimeException('Release status changed during upload.');
        $pdo->prepare('UPDATE release_files SET is_current = 0 WHERE document_id = ? AND is_current = 1')->execute([(int)$doc['id']]);
        $pdo->prepare('UPDATE release_tokens SET revoked_at = NOW() WHERE document_id = ? AND consumed_at IS NULL AND revoked_at IS NULL')->execute([(int)$doc['id']]);
        $ins = $pdo->prepare('INSERT INTO release_files (document_id, stored_name, sha256, file_size, is_current) VALUES (?, ?, ?, ?, 1)');
        $ins->execute([(int)$doc['id'], $storedFile, hash_file('sha256', $destPath), $size]);
        $fileId = (int)$pdo->lastInsertId();
        $delivery = $pdo->prepare('INSERT INTO release_deliveries (document_id, file_id, recipient_email, status) VALUES (?, ?, ?, \'queued\')');
        $delivery->execute([(int)$doc['id'], $fileId, (string)$doc['requester_email']]);
        $pdo->commit();
    } catch (Throwable $ex) {
        if ($pdo->inTransaction()) $pdo->rollBack();
        @unlink($destPath);
        throw $ex;
    }

    $deliveryState = 'queued';
    if ($doc['public_status'] === 'Ready for Release') {
        try {
            $dispatch = osg_dispatch_release_deliveries($pdo, (int)$doc['id']);
            if ($dispatch['accepted'] > 0) {
                $deliveryState = 'sent';
            }
        } catch (Throwable $mailEx) {
            error_log('[Bridge Upload Mail Warning] ' . $mailEx->getMessage());
        }
    }

    echo json_encode([
        'success' => true,
        'control_number' => $controlNumber,
        'delivery' => $deliveryState
    ], JSON_UNESCAPED_SLASHES);
} catch (Throwable $ex) {
    http_response_code(500);
    error_log('[Bridge Upload Error] ' . $ex->getMessage());
    echo json_encode(['success' => false, 'error' => 'Failed to store uploaded release PDF.'], JSON_UNESCAPED_SLASHES);
}

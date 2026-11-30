<?php
// BTA OSG External Intake Portal: Signed Official Release PDF Download
// Serves uploaded official PDF copies only when HMAC token matches AND the
// document status has reached Approved or Ready for Release.

declare(strict_types=1);

require_once __DIR__ . '/../lib/release_link.php';

$cn = strtoupper(trim((string)($_GET['cn'] ?? '')));
$file = basename(trim((string)($_GET['f'] ?? '')));
$sig = strtolower(trim((string)($_GET['sig'] ?? '')));

$expected = osg_sign_release_token($cn, $file);
if ($cn === '' || $file === '' || $expected === '' || preg_match('/^[a-f0-9]{64}$/', $sig) !== 1 || !hash_equals($expected, $sig)) {
    http_response_code(403);
    exit('Invalid download link.');
}

try {
    $pdo = get_db();
    $stmt = $pdo->prepare('SELECT public_status, release_url FROM public_documents WHERE control_number = ?');
    $stmt->execute([$cn]);
    $doc = $stmt->fetch();

    if (!$doc || !in_array((string)$doc['public_status'], ['Approved', 'Ready for Release'], true)) {
        http_response_code(403);
        exit('Official digital release is not available for this document yet.');
    }

    $storedUrl = (string)($doc['release_url'] ?? '');
    if ($storedUrl === '' || !str_contains($storedUrl, 'f=' . rawurlencode($file))) {
        http_response_code(404);
        exit('Requested document file is no longer attached.');
    }

    $baseDir = realpath(__DIR__ . '/../storage/releases');
    $targetPath = $baseDir !== false ? realpath($baseDir . DIRECTORY_SEPARATOR . $file) : false;
    if ($baseDir === false || $targetPath === false || !str_starts_with($targetPath, $baseDir . DIRECTORY_SEPARATOR) || !is_file($targetPath)) {
        http_response_code(404);
        exit('Official PDF file not found.');
    }

    $downloadName = preg_replace('/[^A-Za-z0-9\-]/', '_', $cn) . '.pdf';
    header('Content-Type: application/pdf');
    header('Content-Disposition: inline; filename="' . $downloadName . '"');
    header('Content-Length: ' . (string)filesize($targetPath));
    header('X-Content-Type-Options: nosniff');
    readfile($targetPath);
    exit;
} catch (Throwable $ex) {
    error_log('[Download Error] ' . $ex->getMessage());
    http_response_code(500);
    exit('Unable to deliver official copy right now.');
}

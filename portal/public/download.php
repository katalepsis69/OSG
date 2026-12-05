<?php
declare(strict_types=1);

require_once __DIR__ . '/../lib/db.php';
require_once __DIR__ . '/../lib/public_status.php';
require_once __DIR__ . '/../lib/session.php';
portal_session_start();
header('Cache-Control: no-store, private');
header('Referrer-Policy: no-referrer');
header('X-Content-Type-Options: nosniff');

$rawToken = trim((string)($_POST['token'] ?? $_GET['token'] ?? ''));
if (preg_match('/^[a-f0-9]{64}$/', $rawToken) !== 1) {
    http_response_code(404);
    exit('Release link not found.');
}

if ($_SERVER['REQUEST_METHOD'] === 'GET') {
    $stmt = get_db()->prepare('SELECT 1 FROM release_tokens t JOIN release_files f ON f.id = t.file_id JOIN documents d ON d.id = t.document_id WHERE t.token_hash = ? AND t.consumed_at IS NULL AND t.revoked_at IS NULL AND t.expires_at > NOW() AND f.is_current = 1 AND d.public_status = \'Ready for Release\'');
    $stmt->execute([hash('sha256', $rawToken)]);
    if (!$stmt->fetchColumn()) {
        http_response_code(410);
        exit('This release link is expired, used, or no longer available.');
    }
    if (empty($_SESSION['release_csrf'])) $_SESSION['release_csrf'] = bin2hex(random_bytes(32));
    $csrf = htmlspecialchars((string)$_SESSION['release_csrf'], ENT_QUOTES, 'UTF-8');
    $token = htmlspecialchars($rawToken, ENT_QUOTES, 'UTF-8');
    $ttl = osg_release_token_ttl_hours();
    echo '<!doctype html><html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Download official copy</title><main><h1>Download official copy</h1><p>This private link works once and expires after ' . $ttl . ' hours.</p><form method="post"><input type="hidden" name="token" value="' . $token . '"><input type="hidden" name="csrf" value="' . $csrf . '"><button type="submit">Download PDF</button></form></main></html>';
    exit;
}
if ($_SERVER['REQUEST_METHOD'] !== 'POST') {
    http_response_code(405);
    exit('Method not allowed.');
}
if (!hash_equals((string)($_SESSION['release_csrf'] ?? ''), (string)($_POST['csrf'] ?? ''))) {
    http_response_code(403);
    exit('Invalid request.');
}

$pdo = get_db();
try {
    $pdo->beginTransaction();
    $stmt = $pdo->prepare('SELECT t.id, f.stored_name, d.control_number FROM release_tokens t JOIN release_files f ON f.id = t.file_id JOIN documents d ON d.id = t.document_id WHERE t.token_hash = ? AND t.consumed_at IS NULL AND t.revoked_at IS NULL AND t.expires_at > NOW() AND f.is_current = 1 AND d.public_status = \'Ready for Release\' FOR UPDATE');
    $stmt->execute([hash('sha256', $rawToken)]);
    $release = $stmt->fetch();
    $base = realpath(__DIR__ . '/../storage/releases');
    $path = ($base !== false && preg_match('/^[a-f0-9]{48}\.pdf$/', (string)($release['stored_name'] ?? '')) === 1)
        ? realpath($base . DIRECTORY_SEPARATOR . $release['stored_name']) : false;
    if (!$release || $base === false || $path === false || !str_starts_with($path, $base . DIRECTORY_SEPARATOR) || !is_file($path)) {
        $pdo->rollBack();
        http_response_code(410);
        exit('This release link is expired, used, or no longer available.');
    }
    $consume = $pdo->prepare('UPDATE release_tokens SET consumed_at = NOW() WHERE id = ? AND consumed_at IS NULL AND revoked_at IS NULL');
    $consume->execute([(int)$release['id']]);
    if ($consume->rowCount() !== 1) {
        $pdo->rollBack();
        http_response_code(410);
        exit('This release link was already used.');
    }
    $pdo->commit();

    header('Content-Type: application/pdf');
    header('Content-Disposition: attachment; filename="' . preg_replace('/[^A-Za-z0-9\-]/', '_', (string)$release['control_number']) . '.pdf"');
    header('Content-Length: ' . (string)filesize($path));
    readfile($path);
} catch (Throwable $ex) {
    if ($pdo->inTransaction()) $pdo->rollBack();
    error_log('[Release Download Error] ' . $ex->getMessage());
    http_response_code(500);
    exit('Unable to deliver official copy right now.');
}

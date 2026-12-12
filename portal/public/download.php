<?php
declare(strict_types=1);

require_once __DIR__ . '/../lib/db.php';
require_once __DIR__ . '/../lib/public_status.php';
require_once __DIR__ . '/../lib/session.php';
portal_session_start();
header('Cache-Control: no-store, private');
header('Referrer-Policy: no-referrer');
header('X-Content-Type-Options: nosniff');
header('X-Frame-Options: SAMEORIGIN');
header("Content-Security-Policy: frame-ancestors 'self'");

function osg_render_release_error(int $statusCode, string $heading, string $message): never
{
    http_response_code($statusCode);
    $cssVersion = file_exists(__DIR__ . '/css/portal.css') ? (string)filemtime(__DIR__ . '/css/portal.css') : '1';
    $hEsc = htmlspecialchars($heading, ENT_QUOTES, 'UTF-8');
    $mEsc = htmlspecialchars($message, ENT_QUOTES, 'UTF-8');
    echo '<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width, initial-scale=1.0">'
        . '<title>' . $hEsc . ' - BTA OPSEC Portal</title>'
        . '<link rel="icon" type="image/x-icon" href="favicon.ico">'
        . '<link rel="stylesheet" href="css/portal.css?v=' . $cssVersion . '"></head><body>'
        . '<header class="portal-header"><div class="portal-header-container">'
        . '<img class="portal-brand-seal" src="assets/bta_logo.png" alt="Bangsamoro Parliament Official Seal" width="56" height="56">'
        . '<div class="portal-brand"><span class="portal-brand-sub">Republic of the Philippines &bull; Bangsamoro Autonomous Region in Muslim Mindanao</span>'
        . '<span class="portal-brand-title">Bangsamoro Transition Authority</span>'
        . '<span class="portal-brand-subtitle">Office of the Parliament Secretary (OPSEC) &bull; Official Digital Document Release</span></div>'
        . '</div></header><main class="portal-main"><div class="portal-layout-wrapper"><div class="portal-layout-main" style="max-width: 720px; margin: 0 auto; width: 100%;">'
        . '<section class="portal-card"><div class="portal-card-header"><h1 class="portal-card-title">' . $hEsc . '</h1></div>'
        . '<div class="portal-alert portal-alert-warning" role="alert"><div class="portal-alert-title">Unable to Open Official Copy</div><div>' . $mEsc . '</div></div>'
        . '<p style="margin-top: 1rem; color: var(--color-text-muted);">If your 48-hour link expired or was already used, contact the OPSEC Records Section with your Control Number to request a reissue.</p>'
        . '<div class="portal-release-actions"><a class="portal-btn portal-btn-primary" href="track.php">Track Document Status</a></div>'
        . '</section></div></div></main></body></html>';
    exit;
}

$rawToken = trim((string)($_POST['token'] ?? $_GET['token'] ?? ''));
if (preg_match('/^[a-f0-9]{64}$/', $rawToken) !== 1) {
    osg_render_release_error(404, 'Release Link Not Found', 'The private document link is incomplete or invalid.');
}

$tokenHash = hash('sha256', $rawToken);
$mode = trim((string)($_POST['mode'] ?? $_GET['mode'] ?? ''));
$pdo = get_db();

function osg_resolve_release_path(string $storedName): ?string
{
    $base = realpath(__DIR__ . '/../storage/releases');
    if ($base === false || preg_match('/^[a-f0-9]{48}\.pdf$/', $storedName) !== 1) {
        return null;
    }
    $path = realpath($base . DIRECTORY_SEPARATOR . $storedName);
    if ($path === false || !str_starts_with($path, $base . DIRECTORY_SEPARATOR) || !is_file($path)) {
        return null;
    }
    return $path;
}

function osg_stream_release_pdf(PDO $pdo, array $grant, bool $inline): void
{
    $check = $pdo->prepare(
        "SELECT f.stored_name, d.control_number
         FROM release_files f
         JOIN documents d ON d.id = f.document_id
         WHERE f.id = ? AND f.is_current = 1
           AND d.public_status = 'Ready for Release'
           AND COALESCE(d.is_restricted, 0) = 0"
    );
    $check->execute([(int)$grant['file_id']]);
    $live = $check->fetch();
    $path = $live ? osg_resolve_release_path((string)$live['stored_name']) : null;
    if (!$live || $path === null) {
        osg_render_release_error(410, 'Official Copy Unavailable', 'This official copy is no longer available for release.');
    }

    $safeFilename = preg_replace('/[^A-Za-z0-9\-]/', '_', (string)$live['control_number']) . '.pdf';
    header('Content-Type: application/pdf');
    header('Content-Disposition: ' . ($inline ? 'inline' : 'attachment') . '; filename="' . $safeFilename . '"');
    header('Content-Length: ' . (string)filesize($path));
    readfile($path);
    exit;
}

$activeGrant = osg_read_release_session($_SESSION, $tokenHash, time());

// Stream PDF inline (for printing) or as an attachment (for download) from an active 15-minute session grant.
if (($mode === 'inline' || $mode === 'download') && $activeGrant !== null) {
    if ($mode === 'download' && $_SERVER['REQUEST_METHOD'] === 'POST') {
        if (!hash_equals((string)($_SESSION['release_csrf'] ?? ''), (string)($_POST['csrf'] ?? ''))) {
            osg_render_release_error(403, 'Session Expired', 'Please reload this release page and try again.');
        }
    }
    osg_stream_release_pdf($pdo, $activeGrant, $mode === 'inline');
}

// Unlock step: consumes the one-use DB token and creates a 15-minute session grant
// so the requester can both print and download their official PDF.
if ($_SERVER['REQUEST_METHOD'] === 'POST') {
    if (!hash_equals((string)($_SESSION['release_csrf'] ?? ''), (string)($_POST['csrf'] ?? ''))) {
        osg_render_release_error(403, 'Session Expired', 'Please reload this release page and try again.');
    }
    if ($activeGrant === null) {
        try {
            $pdo->beginTransaction();
            $stmt = $pdo->prepare(
                "SELECT t.id, t.file_id, f.stored_name, d.control_number, d.document_title
                 FROM release_tokens t
                 JOIN release_files f ON f.id = t.file_id
                 JOIN documents d ON d.id = t.document_id
                 WHERE t.token_hash = ?
                   AND t.consumed_at IS NULL
                   AND t.revoked_at IS NULL
                   AND t.expires_at > NOW()
                   AND f.is_current = 1
                   AND d.public_status = 'Ready for Release'
                   AND COALESCE(d.is_restricted, 0) = 0
                 FOR UPDATE"
            );
            $stmt->execute([$tokenHash]);
            $release = $stmt->fetch();
            $path = $release ? osg_resolve_release_path((string)$release['stored_name']) : null;
            if (!$release || $path === null) {
                $pdo->rollBack();
                osg_render_release_error(410, 'Release Link Expired or Used', 'This release link is expired, already used, or no longer available.');
            }
            $consume = $pdo->prepare('UPDATE release_tokens SET consumed_at = NOW() WHERE id = ? AND consumed_at IS NULL AND revoked_at IS NULL');
            $consume->execute([(int)$release['id']]);
            if ($consume->rowCount() !== 1) {
                $pdo->rollBack();
                osg_render_release_error(410, 'Release Link Already Used', 'This private release link was already opened.');
            }
            $pdo->commit();
            osg_grant_release_session(
                $_SESSION,
                $tokenHash,
                (int)$release['file_id'],
                (string)$release['stored_name'],
                (string)$release['control_number'],
                time()
            );
            $activeGrant = osg_read_release_session($_SESSION, $tokenHash, time());
        } catch (Throwable $ex) {
            if ($pdo->inTransaction()) {
                $pdo->rollBack();
            }
            error_log('[Release Download Error] ' . $ex->getMessage());
            osg_render_release_error(500, 'Delivery Temporarily Unavailable', 'Unable to deliver your official copy right now. Please try again in a moment.');
        }
    }
    if ($mode === 'download' && $activeGrant !== null) {
        osg_stream_release_pdf($pdo, $activeGrant, false);
    }
    header('Location: download.php?token=' . rawurlencode($rawToken));
    exit;
}

if ($_SERVER['REQUEST_METHOD'] !== 'GET') {
    osg_render_release_error(405, 'Method Not Allowed', 'Use the button on the release page to access your document.');
}

$docMeta = null;
if ($activeGrant !== null) {
    $metaStmt = $pdo->prepare(
        "SELECT d.control_number, d.document_title
         FROM release_files f
         JOIN documents d ON d.id = f.document_id
         WHERE f.id = ? AND f.is_current = 1
           AND d.public_status = 'Ready for Release'
           AND COALESCE(d.is_restricted, 0) = 0"
    );
    $metaStmt->execute([(int)$activeGrant['file_id']]);
    $docMeta = $metaStmt->fetch() ?: null;
    if ($docMeta === null) {
        $activeGrant = null;
    }
}

if ($activeGrant === null) {
    $stmt = $pdo->prepare(
        "SELECT d.control_number, d.document_title
         FROM release_tokens t
         JOIN release_files f ON f.id = t.file_id
         JOIN documents d ON d.id = t.document_id
         WHERE t.token_hash = ?
           AND t.consumed_at IS NULL
           AND t.revoked_at IS NULL
           AND t.expires_at > NOW()
           AND f.is_current = 1
           AND d.public_status = 'Ready for Release'
           AND COALESCE(d.is_restricted, 0) = 0"
    );
    $stmt->execute([$tokenHash]);
    $docMeta = $stmt->fetch() ?: null;
    if ($docMeta === null) {
        osg_render_release_error(410, 'Release Link Expired or Used', 'This release link is expired, already used, or no longer available.');
    }
}

if (empty($_SESSION['release_csrf'])) {
    $_SESSION['release_csrf'] = bin2hex(random_bytes(32));
}
$csrf = htmlspecialchars((string)$_SESSION['release_csrf'], ENT_QUOTES, 'UTF-8');
$tokenEsc = htmlspecialchars($rawToken, ENT_QUOTES, 'UTF-8');
$cnEsc = htmlspecialchars((string)$docMeta['control_number'], ENT_QUOTES, 'UTF-8');
$titleEsc = htmlspecialchars((string)$docMeta['document_title'], ENT_QUOTES, 'UTF-8');
$ttl = osg_release_token_ttl_hours();
$cssVersion = file_exists(__DIR__ . '/css/portal.css') ? (string)filemtime(__DIR__ . '/css/portal.css') : '1';
?>
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Official Document Release - BTA OPSEC Portal</title>
    <link rel="icon" type="image/x-icon" href="favicon.ico">
    <link rel="stylesheet" href="css/portal.css?v=<?= $cssVersion ?>">
</head>
<body>
    <a class="portal-skip-link" href="#main-content">Skip to main content</a>
    <header class="portal-header">
        <div class="portal-header-container">
            <img class="portal-brand-seal" src="assets/bta_logo.png" alt="Bangsamoro Parliament Official Seal" width="56" height="56">
            <div class="portal-brand">
                <span class="portal-brand-sub">Republic of the Philippines &bull; Bangsamoro Autonomous Region in Muslim Mindanao</span>
                <span class="portal-brand-title">Bangsamoro Transition Authority</span>
                <span class="portal-brand-subtitle">Office of the Parliament Secretary (OPSEC) &bull; Official Digital Document Release</span>
            </div>
        </div>
    </header>

    <main class="portal-main" id="main-content">
        <div class="portal-layout-wrapper">
            <div class="portal-layout-main" style="max-width: 820px; margin: 0 auto; width: 100%;">
                <section class="portal-card">
                    <div class="portal-card-header">
                        <h1 class="portal-card-title">Official Document Copy</h1>
                        <p class="portal-card-subtitle">
                            Control Number: <strong><?= $cnEsc ?></strong> &bull; <?= $titleEsc ?>
                        </p>
                    </div>

                    <?php if ($activeGrant === null): ?>
                        <div class="portal-alert portal-alert-info" role="status">
                            <div class="portal-alert-title">Private Release Link</div>
                            <div>
                                This private link expires <?= (int)$ttl ?> hours after issue and unlocks once. Once unlocked, your browser gets 15 minutes to both print and download the official PDF.
                            </div>
                        </div>
                        <form method="post" style="margin-top: 1.25rem;">
                            <input type="hidden" name="token" value="<?= $tokenEsc ?>">
                            <input type="hidden" name="csrf" value="<?= $csrf ?>">
                            <button type="submit" class="portal-btn portal-btn-primary">Unlock Official Copy (Print &amp; Download)</button>
                        </form>
                    <?php else: ?>
                        <div class="portal-alert portal-alert-success" role="status">
                            <div class="portal-alert-title">Official Copy Unlocked</div>
                            <div>
                                You can now download the PDF or print it directly from this browser window for the next 15 minutes.
                            </div>
                        </div>

                        <div class="portal-release-actions">
                            <form method="post" style="margin: 0;">
                                <input type="hidden" name="token" value="<?= $tokenEsc ?>">
                                <input type="hidden" name="csrf" value="<?= $csrf ?>">
                                <input type="hidden" name="mode" value="download">
                                <button type="submit" class="portal-btn portal-btn-primary">Download Official PDF</button>
                            </form>
                            <button type="button" class="portal-btn portal-btn-secondary" id="btn_print_pdf" onclick="printOfficialPdf()">Print Official Copy</button>
                            <a class="portal-btn-utility" href="download.php?token=<?= rawurlencode($rawToken) ?>&amp;mode=inline" target="_blank" rel="noopener">Open Full-Screen Printable PDF</a>
                        </div>

                        <div class="portal-pdf-preview-wrap">
                            <iframe id="official_pdf_frame"
                                    class="portal-pdf-frame"
                                    title="Official PDF preview for <?= $cnEsc ?>"
                                    src="download.php?token=<?= rawurlencode($rawToken) ?>&amp;mode=inline"></iframe>
                        </div>
                    <?php endif; ?>
                </section>
            </div>
        </div>
    </main>

    <?php if ($activeGrant !== null): ?>
    <script>
        function printOfficialPdf() {
            var frame = document.getElementById('official_pdf_frame');
            try {
                if (frame && frame.contentWindow && frame.contentDocument && frame.contentDocument.contentType === 'application/pdf') {
                    frame.contentWindow.focus();
                    frame.contentWindow.print();
                    return;
                }
            } catch (e) {}
            window.open('download.php?token=<?= rawurlencode($rawToken) ?>&mode=inline', '_blank', 'noopener');
        }
    </script>
    <?php endif; ?>
</body>
</html>

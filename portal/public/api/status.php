<?php
// BTA OSG External Intake Portal: Bridge API - Public Status Update
// Endpoint: POST /api/status.php
// Idempotently updates the document public status and appends a milestone.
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

$rawBody = file_get_contents('php://input');
$data = json_decode($rawBody, true);

if (!is_array($data) || empty($data['control_number']) || empty($data['public_status'])) {
    http_response_code(400);
    echo json_encode([
        'success' => false,
        'error' => 'Missing control_number or public_status in request body.'
    ], JSON_UNESCAPED_SLASHES);
    exit;
}

$controlNumber = trim((string)$data['control_number']);
$publicStatus = trim((string)$data['public_status']);
$rawReleaseUrl = trim((string)($data['release_url'] ?? ''));

$validStatuses = [
    'Received',
    'Under Review',
    'For Processing',
    'Approved',
    'Ready for Release',
    'Rejected'
];

if (!in_array($publicStatus, $validStatuses, true)) {
    http_response_code(400);
    echo json_encode([
        'success' => false,
        'error' => 'Invalid public_status. Allowed values: ' . implode(', ', $validStatuses)
    ], JSON_UNESCAPED_SLASHES);
    exit;
}

// Step 4 digital release exposes verified Google Drive HTTPS links or signed portal PDF links when approved/ready.
$releaseUrl = null;
if ($rawReleaseUrl !== '' && in_array($publicStatus, ['Approved', 'Ready for Release'], true)) {
    $cleanReleaseUrl = osg_sanitize_public_release_url($rawReleaseUrl);
    if ($cleanReleaseUrl !== '') {
        $releaseUrl = $cleanReleaseUrl;
    }
}

try {
    $pdo = get_db();

    // 1. Locate the document
    $docStmt = $pdo->prepare('SELECT id, public_status, release_url FROM documents WHERE control_number = ?');
    $docStmt->execute([$controlNumber]);
    $doc = $docStmt->fetch();

    if (!$doc) {
        http_response_code(404);
        echo json_encode([
            'success' => false,
            'error' => 'Document not found with control number ' . $controlNumber
        ], JSON_UNESCAPED_SLASHES);
        exit;
    }

    $documentId = (int)$doc['id'];
    $currentStatus = (string)$doc['public_status'];
    $currentReleaseUrl = (string)($doc['release_url'] ?? '');

    // 2. Idempotent check: skip only when both status and release link match
    if ($currentStatus === $publicStatus) {
        if ($releaseUrl !== null && $releaseUrl !== $currentReleaseUrl) {
            $updLink = $pdo->prepare('UPDATE documents SET release_url = ? WHERE id = ?');
            $updLink->execute([$releaseUrl, $documentId]);
            echo json_encode([
                'success' => true,
                'control_number' => $controlNumber,
                'status' => $publicStatus,
                'release_url_updated' => true,
                'message' => 'Digital release link updated without duplicating milestone.'
            ], JSON_UNESCAPED_SLASHES);
            exit;
        }
        echo json_encode([
            'success' => true,
            'control_number' => $controlNumber,
            'status' => $publicStatus,
            'message' => 'Status already matches; no milestone appended.'
        ], JSON_UNESCAPED_SLASHES);
        exit;
    }

    // 3. Status has changed: transactionally update status/release link and append unnotified milestone
    $pdo->beginTransaction();

    if ($releaseUrl !== null) {
        $updDoc = $pdo->prepare('UPDATE documents SET public_status = ?, release_url = ? WHERE id = ?');
        $updDoc->execute([$publicStatus, $releaseUrl, $documentId]);
    } else {
        $updDoc = $pdo->prepare('UPDATE documents SET public_status = ? WHERE id = ?');
        $updDoc->execute([$publicStatus, $documentId]);
    }

    $insMs = $pdo->prepare(
        'INSERT INTO public_milestones (document_id, public_status, created_at, notified_at)
         VALUES (?, ?, NOW(), NULL)'
    );
    $insMs->execute([$documentId, $publicStatus]);

    $pdo->commit();

    echo json_encode([
        'success' => true,
        'control_number' => $controlNumber,
        'previous_status' => $currentStatus,
        'current_status' => $publicStatus,
        'message' => 'Public status updated and milestone appended.'
    ], JSON_UNESCAPED_SLASHES);

} catch (Throwable $ex) {
    if (isset($pdo) && $pdo->inTransaction()) {
        $pdo->rollBack();
    }
    http_response_code(500);
    error_log('[Bridge Error] status.php update failed: ' . $ex->getMessage());
    echo json_encode([
        'success' => false,
        'error' => 'Internal database error updating public status.'
    ], JSON_UNESCAPED_SLASHES);
}

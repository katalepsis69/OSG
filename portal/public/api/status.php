<?php
// BTA OSG External Intake Portal: Bridge API - Public Status Update
// Endpoint: POST /api/status.php
// Idempotently updates the document public status and appends a milestone.
// Secured by: X-Bridge-Key header

declare(strict_types=1);

require_once __DIR__ . '/../../lib/bridge_auth.php';
require_once __DIR__ . '/../../lib/public_status.php';
require_once __DIR__ . '/../../lib/release_dispatch.php';

header('Content-Type: application/json; charset=utf-8');

if ($_SERVER['REQUEST_METHOD'] !== 'POST') {
    http_response_code(405);
    echo json_encode(['success' => false, 'error' => 'Method not allowed. Use POST.'], JSON_UNESCAPED_SLASHES);
    exit;
}

require_bridge_auth();

$rawBody = file_get_contents('php://input');
$data = json_decode($rawBody, true);

$allowLegacy = defined('PORTAL_ALLOW_LEGACY_STATUS_UPDATES') && PORTAL_ALLOW_LEGACY_STATUS_UPDATES === true;
$hasRevision = isset($data['portal_revision']);
if (!is_array($data) || empty($data['control_number']) || empty($data['public_status']) || (!$hasRevision && !$allowLegacy)) {
    http_response_code(400);
    echo json_encode([
        'success' => false,
        'error' => 'Missing control_number, public_status, or portal_revision in request body.'
    ], JSON_UNESCAPED_SLASHES);
    exit;
}

$controlNumber = trim((string)$data['control_number']);
$publicStatus = trim((string)$data['public_status']);
$expectedPrevious = isset($data['previous_status']) ? trim((string)$data['previous_status']) : '';
$hasRestricted = array_key_exists('is_restricted', $data);
$isRestricted = $hasRestricted ? (bool)$data['is_restricted'] : false;
$publicNotice = isset($data['public_notice']) ? trim((string)$data['public_notice']) : '';
$revision = 0;
if ($hasRevision) {
    $revision = filter_var($data['portal_revision'], FILTER_VALIDATE_INT, ['options' => ['min_range' => 1]]);
    if ($revision === false) {
        http_response_code(400);
        echo json_encode(['success' => false, 'error' => 'A positive portal_revision is required.'], JSON_UNESCAPED_SLASHES);
        exit;
    }
}

$validStatuses = [
    'Received',
    'Under Review',
    'For Processing',
    'Approved',
    'Ready for Release',
    'Rejected',
    'Cancelled'
];

if (!in_array($publicStatus, $validStatuses, true)) {
    http_response_code(400);
    echo json_encode([
        'success' => false,
        'error' => 'Invalid public_status. Allowed values: ' . implode(', ', $validStatuses)
    ], JSON_UNESCAPED_SLASHES);
    exit;
}

try {
    $pdo = get_db();

    // 1. Locate and lock the document before checking its previous public state.
    $pdo->beginTransaction();
    $docStmt = $pdo->prepare('SELECT id, public_status, portal_revision, COALESCE(is_restricted, 0) AS is_restricted, public_notice FROM documents WHERE control_number = ? FOR UPDATE');
    $docStmt->execute([$controlNumber]);
    $doc = $docStmt->fetch();

    if (!$doc) {
        http_response_code(404);
        $pdo->rollBack();
        echo json_encode([
            'success' => false,
            'error' => 'Document not found with control number ' . $controlNumber
        ], JSON_UNESCAPED_SLASHES);
        exit;
    }

    $documentId = (int)$doc['id'];
    $currentStatus = (string)$doc['public_status'];
    $currentRevision = (int)$doc['portal_revision'];
    $effectiveRestricted = $hasRestricted ? $isRestricted : ((int)($doc['is_restricted'] ?? 0) === 1);
    $effectiveNotice = $effectiveRestricted ? osg_public_restricted_notice($publicNotice !== '' ? $publicNotice : (string)($doc['public_notice'] ?? '')) : null;

    if (!osg_previous_status_matches($expectedPrevious, $currentStatus)) {
        $pdo->rollBack();
        http_response_code(409);
        echo json_encode(['success' => false, 'error' => 'The expected previous status no longer matches.', 'previous_status' => $currentStatus], JSON_UNESCAPED_SLASHES);
        exit;
    }

    if ($hasRevision) {
        $revisionState = osg_public_revision_state($currentRevision, $revision);
        if ($revisionState === 'repeat') {
            $duplicateStmt = $pdo->prepare('SELECT public_status FROM public_milestones WHERE document_id = ? AND revision = ?');
            $duplicateStmt->execute([$documentId, $revision]);
            if ($duplicateStmt->fetchColumn() === $publicStatus) {
                $pdo->commit();
                echo json_encode(['success' => true, 'control_number' => $controlNumber, 'status' => $publicStatus, 'portal_revision' => $revision, 'duplicate' => true], JSON_UNESCAPED_SLASHES);
                exit;
            }
            $pdo->rollBack();
            http_response_code(409);
            echo json_encode(['success' => false, 'error' => 'The revision was already applied with a different status.'], JSON_UNESCAPED_SLASHES);
            exit;
        }
        if ($revisionState !== 'next') {
            $pdo->rollBack();
            http_response_code(409);
            echo json_encode(['success' => false, 'error' => 'Status revisions must be applied in order.', 'expected_revision' => $currentRevision + 1], JSON_UNESCAPED_SLASHES);
            exit;
        }
    }

    if (!osg_public_status_can_transition($currentStatus, $publicStatus)) {
        $pdo->rollBack();
        http_response_code(409);
        echo json_encode([
            'success' => false,
            'error' => 'The public status change is not allowed from the current status.',
            'previous_status' => $currentStatus,
            'current_status' => $publicStatus
        ], JSON_UNESCAPED_SLASHES);
        exit;
    }

    if ($publicStatus === 'Ready for Release' && $effectiveRestricted) {
        $pdo->rollBack();
        http_response_code(409);
        echo json_encode(['success' => false, 'error' => 'Restricted or prohibited documents cannot be marked Ready for Release.'], JSON_UNESCAPED_SLASHES);
        exit;
    }

    if ($publicStatus === 'Ready for Release' && $currentStatus !== 'Ready for Release') {
        $fileStmt = $pdo->prepare('SELECT 1 FROM release_files WHERE document_id = ? AND is_current = 1 LIMIT 1');
        $fileStmt->execute([$documentId]);
        if (!$fileStmt->fetchColumn()) {
            $pdo->rollBack();
            http_response_code(409);
            echo json_encode(['success' => false, 'error' => 'A current release PDF is required before the document can be marked Ready for Release.'], JSON_UNESCAPED_SLASHES);
            exit;
        }
    }

    $nextRevision = $hasRevision ? $revision : $currentRevision + 1;
    $updDoc = $pdo->prepare('UPDATE documents SET public_status = ?, portal_revision = ?, is_restricted = ?, public_notice = ? WHERE id = ?');
    $updDoc->execute([$publicStatus, $nextRevision, $effectiveRestricted ? 1 : 0, $effectiveNotice, $documentId]);
    $revision = $nextRevision;

    if ($publicStatus !== 'Ready for Release' || $effectiveRestricted) {
        $pdo->prepare('UPDATE release_tokens SET revoked_at = NOW() WHERE document_id = ? AND consumed_at IS NULL AND revoked_at IS NULL')->execute([$documentId]);
        $pdo->prepare("UPDATE release_deliveries SET status = 'revoked', updated_at = NOW() WHERE document_id = ? AND status IN ('queued', 'sending', 'failed')")->execute([$documentId]);
    } elseif ($currentStatus !== 'Ready for Release') {
        $queueRelease = $pdo->prepare("INSERT INTO release_deliveries (document_id, file_id, recipient_email, status) SELECT d.id, f.id, d.requester_email, 'queued' FROM documents d JOIN release_files f ON f.document_id = d.id AND f.is_current = 1 WHERE d.id = ? AND d.requester_email IS NOT NULL ON DUPLICATE KEY UPDATE status = 'queued', attempts = 0, last_error = NULL, updated_at = NOW()");
        $queueRelease->execute([$documentId]);
    }

    $insMs = $pdo->prepare(
        'INSERT INTO public_milestones (document_id, revision, public_status, created_at, notified_at)
         VALUES (?, ?, ?, NOW(), NULL)'
    );
    $insMs->execute([$documentId, $revision, $publicStatus]);

    $pdo->commit();

    // Best-effort immediate email dispatch after commit; cron retries any provider error.
    try {
        if ($publicStatus === 'Ready for Release' && !$effectiveRestricted) {
            osg_dispatch_release_deliveries($pdo, $documentId);
        } elseif ($publicStatus === 'Rejected' && $effectiveRestricted) {
            osg_dispatch_prohibited_notice($pdo, $documentId);
        }
    } catch (Throwable $mailEx) {
        error_log('[Bridge Mail Dispatch Warning] ' . $mailEx->getMessage());
    }

    echo json_encode([
        'success' => true,
        'control_number' => $controlNumber,
        'previous_status' => $currentStatus,
        'current_status' => $publicStatus,
        'portal_revision' => $revision,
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

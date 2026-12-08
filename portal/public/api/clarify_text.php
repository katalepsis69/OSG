<?php
// BTA OSG External Intake Portal: Optional AI Title/Description Paraphrase Helper
// Protects requester PII (never sends name/email/phone), requires CSRF + IP rate limit.

declare(strict_types=1);

require_once __DIR__ . '/../../lib/session.php';
require_once __DIR__ . '/../../lib/ratelimit.php';
require_once __DIR__ . '/../../lib/intake_validation.php';
require_once __DIR__ . '/../../lib/gemini_screen.php';

$configPath = __DIR__ . '/../../config/config.php';
if (file_exists($configPath)) {
    require_once $configPath;
}

portal_session_start();
header('Content-Type: application/json; charset=utf-8');

if ($_SERVER['REQUEST_METHOD'] !== 'POST') {
    http_response_code(405);
    echo json_encode(['ok' => false, 'message' => 'Method not allowed.']);
    exit;
}

$rawBody = file_get_contents('php://input');
$input = json_decode(is_string($rawBody) ? $rawBody : '', true);
if (!is_array($input)) {
    http_response_code(400);
    echo json_encode(['ok' => false, 'message' => 'Invalid JSON request body.']);
    exit;
}

portal_csrf_verify(isset($input['csrf_token']) ? (string)$input['csrf_token'] : null);

if (!osg_rate_limit('ai_clarify', 10, 600)) {
    http_response_code(429);
    echo json_encode([
        'ok' => false,
        'message' => 'Too many wording clarification requests. Please wait a few minutes and continue editing manually.'
    ]);
    exit;
}

$draft = [
    'category' => trim((string)($input['category'] ?? '')),
    'subcategory' => trim((string)($input['subcategory'] ?? '')),
    'organization_name' => trim((string)($input['organization_name'] ?? '')),
    'document_title' => trim((string)($input['document_title'] ?? '')),
    'description' => trim((string)($input['description'] ?? '')),
];

$result = osg_clarify_intake_text($draft, osg_intake_categories(), osg_intake_subcategory_labels());
echo json_encode([
    'ok' => $result['ok'],
    'title' => $result['title'],
    'description' => $result['description'],
    'message' => $result['message'],
], JSON_UNESCAPED_UNICODE);

<?php
declare(strict_types=1);

/**
 * Shared system prompt for AI-based public document intake triage across all non-PII fields.
 */
function osg_intake_screen_system_prompt(): string
{
    return 'You screen public document intake submissions for the Bangsamoro Transition Authority Office of the Parliament Secretary (OPSEC). '
        . 'Evaluate ALL provided fields together: Category, Subcategory, Organization (if present), Title, and Description. '
        . 'Accept legitimate citizen, agency, organizational, legislative, financial, or communication requests in English, Filipino/Tagalog, Taglish, Visayan/Cebuano, or Bangsamoro regional languages (Maranao, Maguindanaon, Tausug), even when concise or informal. '
        . 'Reject submissions if ANY of the following apply: '
        . '(1) Profanity, slurs, vulgar insults, harassment, or abusive threats in ANY language or dialect (including English, Tagalog/Filipino, Bisaya, Maranao, Maguindanaon, Tausug, and others). '
        . '(2) Gibberish, random characters, keyboard mash (such as asdf or qwerty), pure numbers or punctuation, placeholder/test text (such as test, sample, dummy, none), promotional spam, fake/nonsense Organization names, or silly/joking/non-genuine text (such as fake trips "around the world and across the seas") or food orders. '
        . '(3) Incoherent or unrelated Title, Description, and Organization (they must all describe one consistent official request, not unrelated topics, copied website boilerplate/privacy disclaimers, or padded filler). '
        . '(4) Clear Category or Subcategory mismatch where the Title/Description obviously belongs under another Category/Subcategory (for example, a Travel Order filed under Memorandum instead of Request for Travel; set field to subcategory or category accordingly, staying lenient on borderline cases). '
        . '(5) Requests explicitly asking for prohibited, confidential, sealed, or restricted government records that cannot be publicly released (such as sealed executive session minutes, private employee medical or disciplinary files, confidential security or intelligence records, or another person\'s private personal data; reject with field set to description and a polite explanation that restricted or prohibited documents cannot be requested through the public portal). '
        . 'Reply ONLY with raw JSON (no markdown code fences) having keys: accepted (boolean), field ("document_title"|"description"|"category"|"subcategory"|"organization_name"), and reason (one calm, polite English sentence explaining how to fix it if rejected).';
}

/**
 * Formats non-PII submission metadata for intake screening or clarification.
 *
 * @param array<string, mixed> $data
 * @param array<string, string> $categoryLabels
 * @param array<string, string> $subcategoryLabels
 */
function osg_intake_screen_user_text(array $data, array $categoryLabels = [], array $subcategoryLabels = []): string
{
    $category = trim((string)($data['category'] ?? ''));
    $subcategory = trim((string)($data['subcategory'] ?? ''));
    $orgName = trim((string)($data['organization_name'] ?? ''));
    $title = trim((string)($data['document_title'] ?? ''));
    $description = trim((string)($data['description'] ?? ''));

    // Never transmit requester PII (full_name, email, phone) to third-party AI providers.
    $lines = [
        'Category: ' . ($categoryLabels[$category] ?? $category),
        'Subcategory: ' . ($subcategoryLabels[$subcategory] ?? $subcategory),
    ];
    if ($orgName !== '') {
        $lines[] = 'Organization: ' . $orgName;
    }
    $lines[] = 'Title: ' . $title;
    $lines[] = 'Description: ' . $description;
    return implode("\n", $lines);
}

/**
 * Extracts and decodes the first JSON object from an LLM text response.
 *
 * @return array<string, mixed>|null
 */
function osg_extract_json_object(string $raw): ?array
{
    $cleaned = trim($raw);
    if ($cleaned === '') {
        return null;
    }

    if (preg_match('/```(?:json)?\s*(\{.*?\})\s*```/is', $cleaned, $m) === 1) {
        $cleaned = $m[1];
    } elseif (!str_starts_with($cleaned, '{') && preg_match('/\{.*\}/s', $cleaned, $m) === 1) {
        $cleaned = $m[0];
    }

    $decoded = json_decode($cleaned, true);
    return is_array($decoded) ? $decoded : null;
}

/**
 * Parses an AI JSON screening verdict safely.
 *
 * @return array{accepted: bool, field: string, reason: string, skipped: bool}|null
 */
function osg_parse_intake_verdict_json(string $raw): ?array
{
    $verdict = osg_extract_json_object($raw);
    if ($verdict === null || !array_key_exists('accepted', $verdict) || !is_bool($verdict['accepted'])) {
        return null;
    }

    $allowedFields = ['document_title', 'description', 'category', 'subcategory', 'organization_name'];
    $field = is_string($verdict['field'] ?? null) ? trim($verdict['field']) : 'description';
    if (!in_array($field, $allowedFields, true)) {
        $field = 'description';
    }
    $reason = is_string($verdict['reason'] ?? null) ? trim($verdict['reason']) : '';

    return [
        'accepted' => $verdict['accepted'],
        'field' => $field,
        'reason' => $reason,
        'skipped' => false
    ];
}

function osg_is_configured_secret(string $value): bool
{
    $trimmed = trim($value);
    if ($trimmed === '') {
        return false;
    }
    return preg_match('/^(REPLACE|YOUR[_\-]|CHANGEME|PASTE|INSERT|TODO|XXX)/i', $trimmed) !== 1;
}

/**
 * Resolves configured Cloudflare and Gemini settings with optional test overrides.
 *
 * @param array<string, string|null> $configOverrides
 * @return array{cf_account_id: string, cf_ai_token: string, cf_ai_model: string, gemini_key: string, gemini_model: string}
 */
function osg_resolve_ai_config(array $configOverrides = []): array
{
    $pick = static function (string $overrideKey, string $constName, string $envName, string $default = '') use ($configOverrides): string {
        if (array_key_exists($overrideKey, $configOverrides)) {
            $val = trim((string)$configOverrides[$overrideKey]);
            return $val !== '' ? $val : $default;
        }
        $val = defined($constName) ? trim((string)constant($constName)) : trim((string)(getenv($envName) ?: ''));
        return $val !== '' ? $val : $default;
    };

    return [
        'cf_account_id' => $pick('cf_account_id', 'CF_ACCOUNT_ID', 'CF_ACCOUNT_ID'),
        'cf_ai_token' => $pick('cf_ai_token', 'CF_AI_TOKEN', 'CF_AI_TOKEN'),
        'cf_ai_model' => $pick('cf_ai_model', 'CF_AI_MODEL', 'CF_AI_MODEL', '@cf/meta/llama-3.3-70b-instruct-fp8-fast'),
        'gemini_key' => $pick('gemini_api_key', 'GEMINI_API_KEY', 'GEMINI_API_KEY'),
        'gemini_model' => $pick('gemini_model', 'GEMINI_SCREEN_MODEL', 'GEMINI_SCREEN_MODEL', 'gemini-3.5-flash-lite'),
    ];
}

/**
 * Runs a single prompt against Cloudflare Workers AI (primary) with Gemini fallback.
 *
 * @param array<string, mixed>|null $geminiSchema
 * @param array<string, string|null> $configOverrides
 * @return array{text: string, blocked: bool, skipped: bool}
 */
function osg_run_ai_chat_with_fallback(
    string $systemPrompt,
    string $userText,
    int $maxTokens = 240,
    ?array $geminiSchema = null,
    array $configOverrides = [],
    ?callable $transport = null
): array {
    $cfg = osg_resolve_ai_config($configOverrides);

    if (osg_is_configured_secret($cfg['cf_account_id']) && osg_is_configured_secret($cfg['cf_ai_token'])) {
        $cfModels = [$cfg['cf_ai_model']];
        if ($cfg['cf_ai_model'] !== '@cf/meta/llama-4-scout-17b-16e-instruct') {
            $cfModels[] = '@cf/meta/llama-4-scout-17b-16e-instruct';
        }
        $cfUrl = 'https://api.cloudflare.com/client/v4/accounts/' . rawurlencode($cfg['cf_account_id']) . '/ai/v1/chat/completions';
        $cfSender = $transport ?? 'osg_cloudflare_http_post';

        foreach ($cfModels as $idx => $candidateModel) {
            $payload = [
                'model' => $candidateModel,
                'temperature' => 0,
                'max_tokens' => $maxTokens,
                'messages' => [
                    ['role' => 'system', 'content' => $systemPrompt],
                    ['role' => 'user', 'content' => $userText],
                ],
            ];
            $res = $cfSender($cfUrl, $cfg['cf_ai_token'], $payload);
            $httpCode = (int)($res['http_code'] ?? 0);
            $body = (string)($res['body'] ?? '');
            $error = (string)($res['error'] ?? '');

            if ($error !== '') {
                error_log('[Cloudflare AI Warning] Transport error (' . $candidateModel . '): ' . $error);
                if ($idx + 1 < count($cfModels)) {
                    continue;
                }
                break;
            }
            if (($httpCode === 404 || $httpCode === 410 || $httpCode === 429 || $httpCode >= 500) && $idx + 1 < count($cfModels)) {
                error_log('[Cloudflare AI Notice] Model ' . $candidateModel . ' returned HTTP ' . $httpCode . '; trying fallback.');
                continue;
            }
            if ($httpCode < 200 || $httpCode >= 300) {
                error_log('[Cloudflare AI Warning] HTTP ' . $httpCode . ' from ' . $candidateModel);
                break;
            }
            $decoded = json_decode($body, true);
            $content = $decoded['choices'][0]['message']['content'] ?? null;
            if (is_string($content) && trim($content) !== '') {
                return ['text' => $content, 'blocked' => false, 'skipped' => false];
            }
            error_log('[Cloudflare AI Warning] Empty choice content from ' . $candidateModel);
            break;
        }
    }

    if (osg_is_configured_secret($cfg['gemini_key'])) {
        $geminiModels = [$cfg['gemini_model']];
        foreach (['gemini-flash-lite-latest', 'gemini-3.5-flash', 'gemini-flash-latest'] as $fb) {
            if (!in_array($fb, $geminiModels, true)) {
                $geminiModels[] = $fb;
            }
        }
        $genConfig = ['temperature' => 0, 'maxOutputTokens' => $maxTokens, 'responseMimeType' => 'application/json'];
        if ($geminiSchema !== null) {
            $genConfig['responseSchema'] = $geminiSchema;
        }
        $payload = [
            'systemInstruction' => ['parts' => [['text' => $systemPrompt]]],
            'contents' => [['parts' => [['text' => $userText]]]],
            'generationConfig' => $genConfig,
        ];
        $gemSender = $transport ?? 'osg_gemini_http_post';

        foreach ($geminiModels as $idx => $candidateModel) {
            $url = 'https://generativelanguage.googleapis.com/v1beta/models/' . rawurlencode($candidateModel) . ':generateContent';
            $res = $gemSender($url, $cfg['gemini_key'], $payload);
            $httpCode = (int)($res['http_code'] ?? 0);
            $body = (string)($res['body'] ?? '');
            $error = (string)($res['error'] ?? '');

            if ($error !== '') {
                error_log('[Gemini Warning] Transport error (' . $candidateModel . '): ' . $error);
                if ($idx + 1 < count($geminiModels)) {
                    continue;
                }
                break;
            }
            if (($httpCode === 404 || $httpCode === 429 || $httpCode >= 500) && $idx + 1 < count($geminiModels)) {
                error_log('[Gemini Notice] Model ' . $candidateModel . ' returned HTTP ' . $httpCode . '; trying fallback.');
                continue;
            }
            if ($httpCode < 200 || $httpCode >= 300) {
                error_log('[Gemini Warning] HTTP ' . $httpCode . ' from ' . $candidateModel);
                break;
            }

            $decoded = json_decode($body, true);
            $blockReasons = ['SAFETY', 'PROHIBITED_CONTENT', 'BLOCKLIST', 'SPII', 'IMAGE_SAFETY'];
            $promptBlock = strtoupper((string)($decoded['promptFeedback']['blockReason'] ?? ''));
            $finishReason = strtoupper((string)($decoded['candidates'][0]['finishReason'] ?? ''));
            if (in_array($promptBlock, $blockReasons, true) || in_array($finishReason, $blockReasons, true)) {
                return ['text' => '', 'blocked' => true, 'skipped' => false];
            }

            $candidateText = $decoded['candidates'][0]['content']['parts'][0]['text'] ?? null;
            if (is_string($candidateText) && trim($candidateText) !== '') {
                return ['text' => $candidateText, 'blocked' => false, 'skipped' => false];
            }
            error_log('[Gemini Warning] Empty candidate response from ' . $candidateModel);
            break;
        }
    }

    return ['text' => '', 'blocked' => false, 'skipped' => true];
}

/**
 * Primary intake triage: Cloudflare Workers AI first, automatic fallback to Gemini.
 * Fails open only when neither provider returns a valid verdict.
 *
 * @param array<string, mixed> $data
 * @param array<string, string> $categoryLabels
 * @param array<string, string> $subcategoryLabels
 * @param array<string, string|null> $configOverrides
 * @return array{accepted: bool, field: string, reason: string, skipped: bool}
 */
function osg_screen_intake_with_ai(
    array $data,
    array $categoryLabels = [],
    array $subcategoryLabels = [],
    array $configOverrides = [],
    ?callable $transport = null
): array {
    $schema = [
        'type' => 'OBJECT',
        'properties' => [
            'accepted' => ['type' => 'BOOLEAN'],
            'field' => [
                'type' => 'STRING',
                'enum' => ['document_title', 'description', 'category', 'subcategory', 'organization_name']
            ],
            'reason' => ['type' => 'STRING']
        ],
        'required' => ['accepted', 'field', 'reason']
    ];

    $aiRes = osg_run_ai_chat_with_fallback(
        osg_intake_screen_system_prompt(),
        osg_intake_screen_user_text($data, $categoryLabels, $subcategoryLabels),
        240,
        $schema,
        $configOverrides,
        $transport
    );

    if ($aiRes['blocked']) {
        return [
            'accepted' => false,
            'field' => 'description',
            'reason' => 'Please remove offensive or prohibited language and describe your official request clearly.',
            'skipped' => false
        ];
    }
    if ($aiRes['skipped']) {
        return ['accepted' => true, 'field' => '', 'reason' => '', 'skipped' => true];
    }

    $parsed = osg_parse_intake_verdict_json($aiRes['text']);
    if ($parsed === null) {
        error_log('[AI Screen Warning] Invalid JSON triage verdict.');
        return ['accepted' => true, 'field' => '', 'reason' => '', 'skipped' => true];
    }
    return $parsed;
}

/**
 * Backward-compatible Gemini-only triage wrapper for unit tests and direct callers.
 *
 * @param array<string, mixed> $data
 * @param array<string, string> $categoryLabels
 * @param array<string, string> $subcategoryLabels
 * @return array{accepted: bool, field: string, reason: string, skipped: bool}
 */
function osg_screen_intake_with_gemini(
    array $data,
    array $categoryLabels = [],
    array $subcategoryLabels = [],
    ?string $apiKey = null,
    ?string $model = null,
    ?callable $transport = null
): array {
    return osg_screen_intake_with_ai(
        $data,
        $categoryLabels,
        $subcategoryLabels,
        [
            'cf_account_id' => '',
            'cf_ai_token' => '',
            'gemini_api_key' => $apiKey ?? (defined('GEMINI_API_KEY') ? (string)GEMINI_API_KEY : (string)(getenv('GEMINI_API_KEY') ?: '')),
            'gemini_model' => $model ?? (defined('GEMINI_SCREEN_MODEL') ? (string)GEMINI_SCREEN_MODEL : (string)(getenv('GEMINI_SCREEN_MODEL') ?: '')),
        ],
        $transport
    );
}

/**
 * Paraphrases and clarifies a user's rough draft title and description without inventing facts.
 *
 * @param array<string, mixed> $data
 * @param array<string, string> $categoryLabels
 * @param array<string, string> $subcategoryLabels
 * @param array<string, string|null> $configOverrides
 * @return array{ok: bool, title: string, description: string, message: string, skipped: bool}
 */
function osg_clarify_intake_text(
    array $data,
    array $categoryLabels = [],
    array $subcategoryLabels = [],
    array $configOverrides = [],
    ?callable $transport = null
): array {
    $title = trim((string)($data['document_title'] ?? ''));
    $description = trim((string)($data['description'] ?? ''));
    if (mb_strlen($title . $description) < 10) {
        return [
            'ok' => false,
            'title' => $title,
            'description' => $description,
            'message' => 'Enter a brief draft title or description first so AI can clarify your wording.',
            'skipped' => true,
        ];
    }

    $sys = 'You help citizens and agencies clarify their draft document title and request description for the Bangsamoro Transition Authority Office of the Parliament Secretary (OPSEC). '
        . 'If the draft contains gibberish, keyboard mash, copied privacy consent boilerplate, profanity, or an off-topic joke/food order, set usable=false and politely explain in message what real details to enter. '
        . 'If the draft expresses a genuine request (in English, Filipino/Tagalog, Taglish, Bisaya, Maranao, Maguindanaon, or Tausug), set usable=true and rewrite title and description in clear, polite, formal administrative English while preserving ONLY facts the user already stated. '
        . 'STRICT RULE: NEVER invent dates, reference numbers, person names, locations, budgets, or claims not written by the user. '
        . 'Keep title concise (5 to 180 characters) and description clear (at least 35 characters, at most 900 characters). '
        . 'Reply ONLY raw JSON (no markdown fences): {"usable":boolean,"title":string,"description":string,"message":string}.';

    $schema = [
        'type' => 'OBJECT',
        'properties' => [
            'usable' => ['type' => 'BOOLEAN'],
            'title' => ['type' => 'STRING'],
            'description' => ['type' => 'STRING'],
            'message' => ['type' => 'STRING'],
        ],
        'required' => ['usable', 'title', 'description', 'message'],
    ];

    $aiRes = osg_run_ai_chat_with_fallback(
        $sys,
        osg_intake_screen_user_text($data, $categoryLabels, $subcategoryLabels),
        420,
        $schema,
        $configOverrides,
        $transport
    );

    if ($aiRes['blocked']) {
        return [
            'ok' => false,
            'title' => $title,
            'description' => $description,
            'message' => 'Please remove offensive language and type your official request clearly.',
            'skipped' => false,
        ];
    }
    if ($aiRes['skipped']) {
        return [
            'ok' => false,
            'title' => $title,
            'description' => $description,
            'message' => 'AI text helper is temporarily unavailable. You can continue writing and submit your draft directly.',
            'skipped' => true,
        ];
    }

    $parsed = osg_extract_json_object($aiRes['text']);
    if ($parsed === null || !array_key_exists('usable', $parsed) || !is_bool($parsed['usable'])) {
        return [
            'ok' => false,
            'title' => $title,
            'description' => $description,
            'message' => 'Could not parse AI clarification output. Please edit your text manually.',
            'skipped' => true,
        ];
    }

    if (!$parsed['usable']) {
        $msg = trim((string)($parsed['message'] ?? ''));
        return [
            'ok' => false,
            'title' => $title,
            'description' => $description,
            'message' => $msg !== '' ? $msg : 'Enter a clear draft describing your actual official request first.',
            'skipped' => false,
        ];
    }

    $newTitle = trim((string)($parsed['title'] ?? ''));
    $newDesc = trim((string)($parsed['description'] ?? ''));
    $msg = trim((string)($parsed['message'] ?? ''));

    return [
        'ok' => true,
        'title' => $newTitle !== '' ? mb_substr($newTitle, 0, 255) : $title,
        'description' => $newDesc !== '' ? mb_substr($newDesc, 0, 1000) : $description,
        'message' => $msg !== '' ? $msg : 'Wording clarified. Please review your title and description before submitting.',
        'skipped' => false,
    ];
}

/**
 * @param array<string, mixed> $payload
 * @return array{http_code: int, body: string, error: string}
 */
function osg_cloudflare_http_post(string $url, string $apiToken, array $payload): array
{
    return osg_portal_http_json_post(
        $url,
        [
            'Authorization: Bearer ' . $apiToken,
            'Content-Type: application/json',
            'Accept: application/json',
        ],
        $payload,
        12
    );
}

/**
 * Default native cURL transport for Gemini REST generateContent calls.
 *
 * @param array<string, mixed> $payload
 * @return array{http_code: int, body: string, error: string}
 */
function osg_gemini_http_post(string $url, string $apiKey, array $payload): array
{
    return osg_portal_http_json_post(
        $url,
        [
            'x-goog-api-key: ' . $apiKey,
            'Content-Type: application/json',
            'Accept: application/json',
        ],
        $payload,
        10
    );
}

/**
 * Shared IPv4-forced native cURL JSON POST helper for AI screening endpoints.
 *
 * @param array<int, string> $headers
 * @param array<string, mixed> $payload
 * @return array{http_code: int, body: string, error: string}
 */
function osg_portal_http_json_post(string $url, array $headers, array $payload, int $timeoutSeconds = 10): array
{
    if (!function_exists('curl_init')) {
        return ['http_code' => 0, 'body' => '', 'error' => 'cURL extension unavailable'];
    }

    $encoded = json_encode($payload, JSON_UNESCAPED_SLASHES | JSON_UNESCAPED_UNICODE);
    if ($encoded === false) {
        return ['http_code' => 0, 'body' => '', 'error' => 'Failed to encode AI screening payload'];
    }

    $ch = curl_init($url);
    curl_setopt_array($ch, [
        CURLOPT_POST => true,
        CURLOPT_POSTFIELDS => $encoded,
        CURLOPT_RETURNTRANSFER => true,
        CURLOPT_HTTPHEADER => $headers,
        CURLOPT_TIMEOUT => $timeoutSeconds,
        CURLOPT_CONNECTTIMEOUT => 4,
        CURLOPT_IPRESOLVE => CURL_IPRESOLVE_V4,
        CURLOPT_SSL_VERIFYPEER => true,
        CURLOPT_SSL_VERIFYHOST => 2,
    ]);

    $caCandidates = [
        __DIR__ . '/../runtime/php/cacert.pem',
        __DIR__ . '/../cacert.pem',
        'C:\Program Files\Git\mingw64\etc\ssl\certs\ca-bundle.crt'
    ];
    foreach ($caCandidates as $ca) {
        if (file_exists($ca)) {
            curl_setopt($ch, CURLOPT_CAINFO, $ca);
            break;
        }
    }

    $response = curl_exec($ch);
    $httpCode = (int)curl_getinfo($ch, CURLINFO_HTTP_CODE);
    $curlError = curl_error($ch);
    unset($ch);

    if ($response === false || $curlError !== '') {
        return ['http_code' => $httpCode, 'body' => '', 'error' => $curlError ?: 'Unknown cURL error'];
    }

    return ['http_code' => $httpCode, 'body' => (string)$response, 'error' => ''];
}

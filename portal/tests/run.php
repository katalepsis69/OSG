<?php
declare(strict_types=1);

$root = dirname(__DIR__);
require_once $root . '/lib/public_status.php';
require_once $root . '/lib/intake_validation.php';
require_once $root . '/lib/gemini_screen.php';

$validBase = [
    'full_name' => 'Amina Noor', 'email' => 'amina@example.com', 'phone' => '09171234567',
    'gender' => 'Female', 'submitter_type' => 'individual', 'organization_name' => '',
    'category' => 'COMM', 'subcategory' => 'COMM_MEMORANDUM',
    'document_title' => 'Community assistance request',
    'description' => str_repeat('Request details for the community office. ', 2),
    'privacy_consent' => '1',
];

$tests = [
    'StatusApi_ReceivedToApproved_IsRefused' => static function (): void {
        if (osg_public_status_can_transition('Received', 'Approved')) {
            throw new RuntimeException('Received must not transition directly to Approved.');
        }
    },
    'StatusApi_ValidWorkflowEdges_AreAccepted' => static function (): void {
        $edges = [
            ['Received', 'Under Review'],
            ['Under Review', 'Approved'],
            ['Under Review', 'Rejected'],
            ['Approved', 'For Processing'],
            ['For Processing', 'Ready for Release'],
            ['For Processing', 'Under Review'],
            ['Ready for Release', 'Under Review'],
        ];
        foreach ($edges as [$from, $to]) {
            if (!osg_public_status_can_transition($from, $to)) {
                throw new RuntimeException("Expected valid transition: {$from} -> {$to}");
            }
        }
    },
    'StatusApi_Cancelled_IsDistinctFromRejected' => static function (): void {
        if (osg_public_status_can_transition('Received', 'Cancelled')) {
            throw new RuntimeException('Cancelled is administrative and must not be a normal workflow target.');
        }
    },
    'StatusApi_UnderReviewCannotSkipApproval' => static function (): void {
        if (osg_public_status_can_transition('Under Review', 'For Processing')) {
            throw new RuntimeException('Documents must be approved before processing.');
        }
    },
    'StatusUpdate_OlderRevision_CannotReplaceNewer' => static function (): void {
        if (osg_public_revision_state(4, 3) !== 'stale') {
            throw new RuntimeException('An older revision must be refused.');
        }
    },
    'StatusUpdate_RepeatedRevision_AddsNoDuplicateMilestone' => static function (): void {
        if (!osg_public_revision_repeat_matches(4, 4, 'Approved', 'Approved')) {
            throw new RuntimeException('An exact repeat must be treated as already applied.');
        }
        if (osg_public_revision_repeat_matches(4, 4, 'Approved', 'Rejected')) {
            throw new RuntimeException('A conflicting repeat must be refused.');
        }
    },
    'StatusUpdate_UnexpectedPreviousStatus_IsRefused' => static function (): void {
        if (osg_previous_status_matches('Approved', 'For Processing')) {
            throw new RuntimeException('A stale expected previous status must be refused.');
        }
        if (!osg_previous_status_matches('', 'For Processing') || !osg_previous_status_matches('For Processing', 'For Processing')) {
            throw new RuntimeException('A missing or matching previous status must be accepted.');
        }
    },
    'StatusUpdate_UnexpectedRevisionGap_IsRefused' => static function (): void {
        if (osg_public_revision_state(4, 6) !== 'gap' || osg_public_revision_state(4, 5) !== 'next') {
            throw new RuntimeException('Only the next revision may be applied.');
        }
    },
    'ReleaseToken_ExpiresAt48Hours' => static function (): void {
        if (osg_release_token_ttl_hours() !== 48) {
            throw new RuntimeException('Release links must expire after 48 hours.');
        }
    },
    'Gender_RequiresMaleOrFemale' => static function () use ($validBase): void {
        foreach (['Prefer not to say', '', 'Other'] as $bad) {
            $result = osg_validate_intake(array_merge($validBase, ['gender' => $bad]));
            if (!isset($result['errors']['gender'])) {
                throw new RuntimeException('Gender must be Male or Female; accepted: ' . $bad);
            }
        }
    },
    'OrganizationSubmission_RequiresRepresentativeAndOrganization' => static function () use ($validBase): void {
        $result = osg_validate_intake(array_merge($validBase, ['submitter_type' => 'organization', 'organization_name' => '']));
        if (!isset($result['errors']['organization_name'])) {
            throw new RuntimeException('An organization submission needs an organization name.');
        }
        $ok = osg_validate_intake(array_merge($validBase, ['submitter_type' => 'organization', 'organization_name' => 'Community Office']));
        if ($ok['errors'] !== [] || $ok['organization_name'] !== 'Community Office') {
            throw new RuntimeException('Organization name must be kept for that submission.');
        }
    },
    'IndividualSubmission_DropsOldOrganizationValue' => static function () use ($validBase): void {
        $result = osg_validate_intake(array_merge($validBase, ['organization_name' => 'Leftover Org']));
        if ($result['organization_name'] !== '') {
            throw new RuntimeException('An individual submission must not keep an organization value.');
        }
    },
    'CategoryPair_RejectsWrongParent' => static function () use ($validBase): void {
        $result = osg_validate_intake(array_merge($validBase, ['subcategory' => 'LEG_BAA']));
        if (!isset($result['errors']['subcategory'])) {
            throw new RuntimeException('A child category from another parent must be refused.');
        }
        $result = osg_validate_intake(array_merge($validBase, ['category' => 'TO', 'subcategory' => 'COMM_TRAVEL_REQUEST']));
        if (!isset($result['errors']['category'])) {
            throw new RuntimeException('Retired Travel Order category must be refused; travel belongs under COMM.');
        }
        $result = osg_validate_intake(array_merge($validBase, ['category' => '', 'subcategory' => '']));
        if (!isset($result['errors']['category'])) {
            throw new RuntimeException('A missing parent category must be refused.');
        }
    },
    'Title_Length4Rejected_Length5Accepted' => static function () use ($validBase): void {
        if (!isset(osg_validate_intake(array_merge($validBase, ['document_title' => 'Four']))['errors']['document_title'])) {
            throw new RuntimeException('A 4-character title must be refused.');
        }
        if (isset(osg_validate_intake(array_merge($validBase, ['document_title' => 'Five!']))['errors']['document_title'])) {
            throw new RuntimeException('A 5-character title must be accepted.');
        }
    },
    'Description_Length29Rejected_Length30And1000Accepted_Length1001Rejected' => static function () use ($validBase): void {
        if (!isset(osg_validate_intake(array_merge($validBase, ['description' => str_repeat('a', 29)]))['errors']['description'])) {
            throw new RuntimeException('29 characters must be refused.');
        }
        if (isset(osg_validate_intake(array_merge($validBase, ['description' => str_repeat('a', 30)]))['errors']['description'])) {
            throw new RuntimeException('30 characters must be accepted.');
        }
        if (isset(osg_validate_intake(array_merge($validBase, ['description' => str_repeat('a', 1000)]))['errors']['description'])) {
            throw new RuntimeException('1,000 characters must be accepted.');
        }
        if (!isset(osg_validate_intake(array_merge($validBase, ['description' => str_repeat('a', 1001)]))['errors']['description'])) {
            throw new RuntimeException('1,001 characters must be refused.');
        }
    },
    'Intake_ValidOrganizationSubmissionIsNormalized' => static function () use ($validBase): void {
        $result = osg_validate_intake(array_merge($validBase, [
            'phone' => '639171234567', 'submitter_type' => 'organization', 'organization_name' => 'Community Office',
        ]));
        if ($result['errors'] !== [] || $result['phone'] !== '+639171234567' || $result['organization_name'] !== 'Community Office') {
            throw new RuntimeException('Valid intake data must pass and normalize its phone number.');
        }
    },
    'Intake_MismatchedSubcategoryGenderAndMissingConsentAreRejected' => static function () use ($validBase): void {
        $result = osg_validate_intake(array_merge($validBase, [
            'gender' => 'Prefer not to say', 'subcategory' => 'LEG_BAA',
        ]));
        unset($result['errors']['privacy_consent']);
        $result = osg_validate_intake(array_merge($validBase, [
            'gender' => 'Prefer not to say', 'subcategory' => 'LEG_BAA', 'privacy_consent' => '',
        ]));
        if (!isset($result['errors']['gender'], $result['errors']['subcategory'], $result['errors']['privacy_consent'])) {
            throw new RuntimeException('Invalid gender, mismatched child category, and missing consent must be refused.');
        }
    },
    'GeminiScreen_UnconfiguredKey_SkipsAndAccepts' => static function () use ($validBase): void {
        $called = false;
        $res = osg_screen_intake_with_gemini($validBase, [], [], '', 'gemini-3.5-flash-lite', static function () use (&$called): array {
            $called = true;
            return ['http_code' => 200, 'body' => '', 'error' => ''];
        });
        if ($called || !$res['accepted'] || !$res['skipped']) {
            throw new RuntimeException('Missing Gemini key must skip remote call and fail open.');
        }
    },
    'GeminiScreen_RejectsUselessSubmission_WithoutSendingPii' => static function () use ($validBase): void {
        $capturedPayload = null;
        $junk = array_merge($validBase, [
            'full_name' => 'Private Citizen',
            'email' => 'secret@example.com',
            'phone' => '09171234567',
            'document_title' => 'asdfg',
            'description' => str_repeat('asdf ', 8),
        ]);
        $res = osg_screen_intake_with_gemini($junk, ['COMM' => 'Regular Communications (COMM)'], ['COMM_MEMORANDUM' => 'Memorandum'], 'test-key-123', 'gemini-3.5-flash-lite', static function (string $url, string $key, array $payload) use (&$capturedPayload): array {
            $capturedPayload = $payload;
            $verdict = json_encode(['accepted' => false, 'field' => 'document_title', 'reason' => 'Please enter a clear document title describing your request.']);
            return [
                'http_code' => 200,
                'body' => json_encode(['candidates' => [['content' => ['parts' => [['text' => $verdict]]]]]]),
                'error' => '',
            ];
        });
        $promptText = json_encode($capturedPayload);
        if (str_contains((string)$promptText, 'Private Citizen') || str_contains((string)$promptText, 'secret@example.com') || str_contains((string)$promptText, '09171234567')) {
            throw new RuntimeException('Gemini payload must never include requester PII.');
        }
        if ($res['accepted'] !== false || $res['field'] !== 'document_title' || $res['skipped'] !== false) {
            throw new RuntimeException('Gemini rejection verdict must surface field and reason.');
        }
    },
    'GeminiScreen_NetworkOrQuotaFailure_FailsOpenGracefully' => static function () use ($validBase): void {
        $res = osg_screen_intake_with_gemini($validBase, [], [], 'test-key-123', 'gemini-3.5-flash-lite', static function (): array {
            return ['http_code' => 429, 'body' => '{"error":{"code":429}}', 'error' => ''];
        });
        if (!$res['accepted'] || !$res['skipped']) {
            throw new RuntimeException('Rate-limited Gemini call must fail open so legitimate submissions proceed.');
        }
    },
    'GeminiScreen_SafetyBlockedResponse_IsRejected' => static function () use ($validBase): void {
        $res = osg_screen_intake_with_gemini($validBase, [], [], 'test-key-123', 'gemini-3.5-flash-lite', static function (): array {
            return [
                'http_code' => 200,
                'body' => json_encode(['candidates' => [['finishReason' => 'SAFETY']]]),
                'error' => '',
            ];
        });
        if ($res['accepted'] !== false || $res['skipped'] !== false || $res['field'] !== 'description') {
            throw new RuntimeException('Gemini SAFETY block must reject instead of failing open.');
        }
    },
    'GeminiScreen_TransportTimeout_RetriesFallbackAndRejects' => static function () use ($validBase): void {
        $attempts = [];
        $res = osg_screen_intake_with_gemini($validBase, [], [], 'test-key-123', 'gemini-3.5-flash-lite', static function (string $url) use (&$attempts): array {
            $attempts[] = $url;
            if (count($attempts) === 1) {
                return ['http_code' => 0, 'body' => '', 'error' => 'Operation timed out after 10000 milliseconds'];
            }
            $verdict = json_encode(['accepted' => false, 'field' => 'subcategory', 'reason' => 'Select Request for Travel instead of Memorandum.']);
            return [
                'http_code' => 200,
                'body' => json_encode(['candidates' => [['content' => ['parts' => [['text' => $verdict]]]]]]),
                'error' => '',
            ];
        });
        if (count($attempts) < 2 || $res['accepted'] !== false || $res['field'] !== 'subcategory') {
            throw new RuntimeException('Transport timeout must retry fallback model before failing open.');
        }
    },
    'FullName_RejectsPlaceholdersAndDigits_AcceptsRegionalNames' => static function () use ($validBase): void {
        foreach (['asdf', 'askdjfh', 'qwertyui zxcvbn', 'A B', 'test', '12345', 'https://spam.example'] as $badName) {
            $res = osg_validate_intake(array_merge($validBase, ['full_name' => $badName]));
            if (!isset($res['errors']['full_name'])) {
                throw new RuntimeException('Placeholder, random-character, or numeric full_name must be rejected: ' . $badName);
            }
        }
        foreach (['Bai Sittie Al-Mansoor', 'Juan Dela Cruz', 'Ma. Clara O\'Connor'] as $goodName) {
            $res = osg_validate_intake(array_merge($validBase, ['full_name' => $goodName]));
            if (isset($res['errors']['full_name'])) {
                throw new RuntimeException('Legitimate requester name must pass: ' . $goodName);
            }
        }
    },
    'Description_RejectsCopiedPrivacyConsentText' => static function () use ($validBase): void {
        $consentCopy = 'I consent to the collection and processing of my contact information and document details solely for the purposes of public document tracking, verification, and status monitoring by the Bangsamoro Transition Authority - Office of the Parliament Secretary (OPSEC) in compliance with the Data Privacy Act of 2012.';
        $res = osg_validate_intake(array_merge($validBase, ['description' => $consentCopy]));
        if (!isset($res['errors']['description'])) {
            throw new RuntimeException('Pasted privacy consent text must be rejected in description.');
        }
    },
    'CloudflarePrimary_ParsesMarkdownFencedJsonAndSkipsGemini' => static function () use ($validBase): void {
        $urlsCalled = [];
        $res = osg_screen_intake_with_ai(
            $validBase,
            ['COMM' => 'Regular Communications (COMM)'],
            ['COMM_TRAVEL_REQUEST' => 'Request for Travel'],
            [
                'cf_account_id' => '907c14708b8e52425e58da287b244271',
                'cf_ai_token' => 'cf-token-live',
                'gemini_api_key' => 'gemini-key-live',
            ],
            static function (string $url) use (&$urlsCalled): array {
                $urlsCalled[] = $url;
                $fenced = "```json\n{\"accepted\":false,\"field\":\"description\",\"reason\":\"Describe an actual travel request.\"}\n```";
                return [
                    'http_code' => 200,
                    'body' => json_encode(['choices' => [['message' => ['content' => $fenced]]]]),
                    'error' => '',
                ];
            }
        );
        if (count($urlsCalled) !== 1 || !str_contains($urlsCalled[0], 'api.cloudflare.com') || $res['accepted'] !== false || $res['field'] !== 'description') {
            throw new RuntimeException('Cloudflare primary verdict must short-circuit Gemini and parse fenced JSON.');
        }
    },
    'CloudflarePrimary_FallsBackToGeminiOnCloudflareFailure' => static function () use ($validBase): void {
        $urlsCalled = [];
        $res = osg_screen_intake_with_ai(
            $validBase,
            [],
            [],
            [
                'cf_account_id' => '907c14708b8e52425e58da287b244271',
                'cf_ai_token' => 'cf-token-live',
                'gemini_api_key' => 'gemini-key-live',
            ],
            static function (string $url) use (&$urlsCalled): array {
                $urlsCalled[] = $url;
                if (str_contains($url, 'api.cloudflare.com')) {
                    return ['http_code' => 503, 'body' => 'Cloudflare busy', 'error' => ''];
                }
                $verdict = json_encode(['accepted' => false, 'field' => 'document_title', 'reason' => 'Provide a valid document title.']);
                return [
                    'http_code' => 200,
                    'body' => json_encode(['candidates' => [['content' => ['parts' => [['text' => $verdict]]]]]]),
                    'error' => '',
                ];
            }
        );
        if (count($urlsCalled) < 3 || !str_contains(end($urlsCalled), 'generativelanguage.googleapis.com') || $res['accepted'] !== false || $res['field'] !== 'document_title') {
            throw new RuntimeException('When Cloudflare fails across models, screening must fall back to Gemini.');
        }
    },
    'ClarifyText_ShortDraftRefusedWithoutCallingAi' => static function () use ($validBase): void {
        $called = false;
        $res = osg_clarify_intake_text(
            array_merge($validBase, ['document_title' => 'Hi', 'description' => 'Help']),
            [],
            [],
            ['cf_account_id' => '907c14708b8e52425e58da287b244271', 'cf_ai_token' => 'cf-live'],
            static function () use (&$called): array {
                $called = true;
                return ['http_code' => 200, 'body' => '', 'error' => ''];
            }
        );
        if ($called || $res['ok'] !== false) {
            throw new RuntimeException('Very short draft must be declined locally before spending AI quota.');
        }
    },
    'ClarifyText_ParaphrasesDraftWithoutSendingPii' => static function () use ($validBase): void {
        $captured = null;
        $res = osg_clarify_intake_text(
            array_merge($validBase, [
                'full_name' => 'Secret Citizen',
                'email' => 'secret@example.com',
                'phone' => '09171234567',
                'document_title' => 'request endorsement seminar',
                'description' => 'need endorsement letter from opsec for youth leadership seminar cotabato dec 20',
            ]),
            osg_intake_categories(),
            osg_intake_subcategory_labels(),
            ['cf_account_id' => '907c14708b8e52425e58da287b244271', 'cf_ai_token' => 'cf-live'],
            static function (string $url, string $tok, array $payload) use (&$captured): array {
                $captured = json_encode($payload);
                $json = json_encode([
                    'usable' => true,
                    'title' => 'Request for Official Endorsement for Youth Leadership Seminar',
                    'description' => 'Requesting an official endorsement letter from OPSEC for the youth leadership seminar in Cotabato City on December 20.',
                    'message' => 'Wording clarified. Review before submitting.'
                ]);
                return [
                    'http_code' => 200,
                    'body' => json_encode(['choices' => [['message' => ['content' => $json]]]]),
                    'error' => '',
                ];
            }
        );
        if (str_contains((string)$captured, 'Secret Citizen') || str_contains((string)$captured, 'secret@example.com')) {
            throw new RuntimeException('Clarify endpoint must never forward requester PII to AI.');
        }
        if (!$res['ok'] || !str_contains($res['description'], 'Cotabato City')) {
            throw new RuntimeException('Clarify helper must return paraphrased title and description.');
        }
    },
    'ReleaseSessionGrant_AllowsBothPrintAndDownloadFor15MinutesThenExpires' => static function (): void {
        $session = [];
        $hash = hash('sha256', str_repeat('a', 64));
        $now = 1700000000;
        osg_grant_release_session($session, $hash, 42, str_repeat('b', 48) . '.pdf', 'COMM-2026-0001-ABCD', $now);
        $active = osg_read_release_session($session, $hash, $now + 899);
        if ($active === null || $active['file_id'] !== 42 || $active['control_number'] !== 'COMM-2026-0001-ABCD') {
            throw new RuntimeException('Release session grant must remain readable for both print and download within 15 minutes.');
        }
        if (osg_read_release_session($session, $hash, $now + 901) !== null) {
            throw new RuntimeException('Release session grant must expire after 15 minutes.');
        }
        if (osg_read_release_session($session, hash('sha256', str_repeat('c', 64)), $now + 10) !== null) {
            throw new RuntimeException('Mismatched token hash must not read another release grant.');
        }
    },
    'RestrictedNotice_SanitizesAndDefaultsWhenBlank' => static function (): void {
        $default = osg_public_restricted_notice('   ');
        if (!str_contains(strtolower($default), 'restricted') && !str_contains(strtolower($default), 'prohibited')) {
            throw new RuntimeException('Blank restricted notice must fall back to a clear restricted/prohibited message.');
        }
        $capped = osg_public_restricted_notice(str_repeat('x', 300));
        if (mb_strlen($capped) !== 255) {
            throw new RuntimeException('Public restricted notice must cap at 255 characters.');
        }
    },
    'PublicProgressSteps_MapsAllWorkflowAndStoppedStates' => static function (): void {
        $cases = [
            'Received' => [20, 0, false],
            'Under Review' => [40, 1, false],
            'Approved' => [60, 2, false],
            'For Processing' => [80, 3, false],
            'Ready for Release' => [100, 4, false],
        ];
        foreach ($cases as $status => [$pct, $idx, $stopped]) {
            $p = osg_public_progress_steps($status);
            if ($p['percent'] !== $pct || $p['active_index'] !== $idx || $p['stopped'] !== $stopped || count($p['steps']) !== 5) {
                throw new RuntimeException("Unexpected progress model for {$status}.");
            }
        }
        $prohibited = osg_public_progress_steps('Rejected', true);
        if (!$prohibited['stopped'] || $prohibited['percent'] !== 40 || $prohibited['stop_label'] !== 'Restricted / Prohibited') {
            throw new RuntimeException('Rejected restricted document must render as stopped Restricted / Prohibited.');
        }
    },
    'GeminiScreen_PromptCoversProhibitedDocuments' => static function (): void {
        $prompt = strtolower(osg_intake_screen_system_prompt());
        if (!str_contains($prompt, 'prohibited') || !str_contains($prompt, 'restricted')) {
            throw new RuntimeException('Intake screening prompt must explicitly guard against prohibited/restricted record requests.');
        }
    },
];

$failed = 0;
foreach ($tests as $name => $test) {
    try {
        $test();
        echo "PASS {$name}\n";
    } catch (Throwable $ex) {
        $failed++;
        echo "FAIL {$name}: {$ex->getMessage()}\n";
    }
}

exit($failed === 0 ? 0 : 1);

<?php
declare(strict_types=1);

$root = dirname(__DIR__);
require_once $root . '/lib/public_status.php';
require_once $root . '/lib/intake_validation.php';

$validBase = [
    'full_name' => 'Amina Noor', 'email' => 'amina@example.com', 'phone' => '09171234567',
    'gender' => 'Female', 'submitter_type' => 'individual', 'organization_name' => '',
    'category' => 'COMM', 'subcategory' => 'COMM_GENERAL',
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
        $result = osg_validate_intake(array_merge($validBase, ['subcategory' => 'LEG_OPINION']));
        if (!isset($result['errors']['subcategory'])) {
            throw new RuntimeException('A child category from another parent must be refused.');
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
            'gender' => 'Prefer not to say', 'subcategory' => 'LEG_OPINION',
        ]));
        unset($result['errors']['privacy_consent']);
        $result = osg_validate_intake(array_merge($validBase, [
            'gender' => 'Prefer not to say', 'subcategory' => 'LEG_OPINION', 'privacy_consent' => '',
        ]));
        if (!isset($result['errors']['gender'], $result['errors']['subcategory'], $result['errors']['privacy_consent'])) {
            throw new RuntimeException('Invalid gender, mismatched child category, and missing consent must be refused.');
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

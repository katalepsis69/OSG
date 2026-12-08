<?php
declare(strict_types=1);

function osg_intake_categories(): array
{
    return [
        'COMM' => 'Regular Communications (COMM)',
        'LEG'  => 'Legislative Documents (LEG)',
        'FIN'  => 'Financial & Budgetary Submissions (FIN)',
    ];
}

function osg_intake_subcategory_labels(): array
{
    return [
        'COMM_MEMORANDUM' => 'Memorandum',
        'COMM_TRAVEL_REQUEST' => 'Request for Travel',
        'COMM_EMAIL' => 'Regular Communication (thru email)',
        'COMM_JOURNALS' => 'Journals',
        'COMM_ENDORSEMENT' => 'Endorsement Letter',
        'COMM_TRANSMITTAL' => 'Transmittal',
        'COMM_SIGNATURE_REQUEST' => 'Request for Signature',
        'COMM_INVITATION' => 'Invitation',
        'COMM_SOLICITATION' => 'Solicitation',
        'LEG_BAA' => 'Bangsamoro Autonomy Act',
        'LEG_APPROVED_RESOLUTION' => 'Approved Resolution',
        'LEG_BILLS' => 'Bills',
        'LEG_PROPOSED_RESOLUTION' => 'Proposed Resolution',
        'LEG_JOURNALS' => 'Journals',
        'FIN_BUDGET' => 'Budget proposal',
        'FIN_ALLOCATION' => 'Fund allocation',
        'FIN_REPORT' => 'Financial report',
        'FIN_BILLING' => 'Billing or payment request',
        'FIN_LIQUIDATION' => 'Liquidation',
        'FIN_OTHER' => 'Other financial matter',
    ];
}

function osg_intake_subcategories(): array
{
    return [
        'COMM' => [
            'COMM_MEMORANDUM',
            'COMM_TRAVEL_REQUEST',
            'COMM_EMAIL',
            'COMM_JOURNALS',
            'COMM_ENDORSEMENT',
            'COMM_TRANSMITTAL',
            'COMM_SIGNATURE_REQUEST',
            'COMM_INVITATION',
            'COMM_SOLICITATION',
        ],
        'LEG' => [
            'LEG_BAA',
            'LEG_APPROVED_RESOLUTION',
            'LEG_BILLS',
            'LEG_PROPOSED_RESOLUTION',
            'LEG_JOURNALS',
        ],
        'FIN' => [
            'FIN_BUDGET',
            'FIN_ALLOCATION',
            'FIN_REPORT',
            'FIN_BILLING',
            'FIN_LIQUIDATION',
            'FIN_OTHER',
        ],
    ];
}

function osg_is_plausible_person_name(string $name): bool
{
    if (preg_match('/^\p{L}[\p{L}\'\.\-]*(?:\s+\p{L}[\p{L}\'\.\-]*)+$/u', $name) !== 1) {
        return false;
    }
    if (preg_match('/\p{L}{2,}/u', $name) !== 1) {
        return false;
    }
    if (preg_match('/(.)\1{3,}/u', $name) === 1) {
        return false;
    }
    if (preg_match('/(?:qwerty|asdf|zxcvb|hjkl|yuiop|qwert|dfghj)/i', $name) === 1) {
        return false;
    }
    if (preg_match('/[bcdfghjklmnpqrstvwxyz]{5,}/i', $name) === 1) {
        return false;
    }
    if (preg_match('/\b[bcdfghjklmnpqrstvwxz]{4,}\b/i', $name) === 1) {
        return false;
    }
    return true;
}

function osg_validate_intake(array $data): array
{
    $errors = [];
    $name = trim((string)($data['full_name'] ?? ''));
    $email = trim((string)($data['email'] ?? ''));
    $phone = trim((string)($data['phone'] ?? ''));
    $gender = trim((string)($data['gender'] ?? ''));
    $submitterType = trim((string)($data['submitter_type'] ?? ''));
    $organization = trim((string)($data['organization_name'] ?? ''));
    $category = trim((string)($data['category'] ?? ''));
    $subcategory = trim((string)($data['subcategory'] ?? ''));
    $title = trim((string)($data['document_title'] ?? ''));
    $description = trim((string)($data['description'] ?? ''));

    if ($name === '' || mb_strlen($name) > 150) {
        $errors['full_name'] = 'Enter a name up to 150 characters.';
    } elseif (!osg_is_plausible_person_name($name)
        || in_array(strtolower($name), ['test user', 'sample user', 'john doe', 'jane doe', 'test test'], true)
    ) {
        $errors['full_name'] = 'Enter your real first and last name (no random characters, numbers, or placeholders).';
    }
    if (!filter_var($email, FILTER_VALIDATE_EMAIL) || mb_strlen($email) > 190) $errors['email'] = 'Enter a valid email address.';
    $cleanPhone = preg_replace('/[\s\-]/', '', $phone);
    if (str_starts_with($cleanPhone, '639') && strlen($cleanPhone) === 12) $cleanPhone = '+' . $cleanPhone;
    if (!preg_match('/^(09\d{9}|\+639\d{9})$/', $cleanPhone)) $errors['phone'] = 'Enter a valid Philippine mobile number.';
    if (!in_array($gender, ['Male', 'Female'], true)) $errors['gender'] = 'Select Male or Female.';
    if (!in_array($submitterType, ['individual', 'organization'], true)) $errors['submitter_type'] = 'Select how you are submitting.';
    if ($submitterType === 'organization' && ($organization === '' || mb_strlen($organization) > 190)) $errors['organization_name'] = 'Enter the organization name, up to 190 characters.';
    if ($submitterType === 'individual') $organization = '';
    $subcategories = osg_intake_subcategories();
    if (!isset($subcategories[$category])) $errors['category'] = 'Select a document category.';
    if (!isset($subcategories[$category]) || !in_array($subcategory, $subcategories[$category], true)) $errors['subcategory'] = 'Select a subcategory that matches the document category.';
    if (mb_strlen($title) < 5 || mb_strlen($title) > 255) $errors['document_title'] = 'Enter a title between 5 and 255 characters.';
    if (mb_strlen($description) < 30 || mb_strlen($description) > 1000) {
        $errors['description'] = 'Enter a description between 30 and 1,000 characters.';
    } elseif (stripos($description, 'solely for the purposes of public document tracking') !== false
        && stripos($description, 'Data Privacy Act of 2012') !== false
    ) {
        $errors['description'] = 'Describe your own document request instead of copying the privacy consent text.';
    }
    if (($data['privacy_consent'] ?? '') !== '1') $errors['privacy_consent'] = 'Consent is required to submit this request.';

    return ['errors' => $errors, 'phone' => $cleanPhone, 'organization_name' => $organization];
}

<?php
declare(strict_types=1);

function osg_intake_subcategories(): array
{
    return [
        'COMM' => ['COMM_GENERAL', 'COMM_INFO_REQUEST', 'COMM_ASSISTANCE', 'COMM_INVITATION', 'COMM_FEEDBACK', 'COMM_OTHER'],
        'LEG' => ['LEG_OPINION', 'LEG_BILL_PROPOSAL', 'LEG_RESOLUTION', 'LEG_POSITION', 'LEG_SUPPORTING', 'LEG_OTHER'],
        'FIN' => ['FIN_BUDGET', 'FIN_ALLOCATION', 'FIN_REPORT', 'FIN_BILLING', 'FIN_LIQUIDATION', 'FIN_OTHER'],
        'TO' => ['TO_SPECIAL_ORDER', 'TO_TRAVEL_AUTHORITY', 'TO_ITINERARY', 'TO_DESIGNATION', 'TO_COMPLETION', 'TO_OTHER'],
    ];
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

    if ($name === '' || mb_strlen($name) > 150) $errors['full_name'] = 'Enter a name up to 150 characters.';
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
    if (mb_strlen($description) < 30 || mb_strlen($description) > 1000) $errors['description'] = 'Enter a description between 30 and 1,000 characters.';
    if (($data['privacy_consent'] ?? '') !== '1') $errors['privacy_consent'] = 'Consent is required to submit this request.';

    return ['errors' => $errors, 'phone' => $cleanPhone, 'organization_name' => $organization];
}

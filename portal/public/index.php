<?php
// BTA OSG External Intake Portal: Public Submission Page
// Bangsamoro Transition Authority - Office of the Secretary-General
// Collects public submissions, validates input, dispatches 6-digit email OTP.

declare(strict_types=1);

require_once __DIR__ . '/../lib/db.php';
require_once __DIR__ . '/../lib/mail.php';
require_once __DIR__ . '/../lib/ratelimit.php';
require_once __DIR__ . '/../lib/session.php';
require_once __DIR__ . '/../lib/intake_validation.php';
require_once __DIR__ . '/../lib/gemini_screen.php';
portal_session_start();

$errors = [];
$formData = [
    'full_name' => '',
    'email' => '',
    'phone' => '',
    'gender' => '',
    'submitter_type' => 'individual',
    'organization_name' => '',
    'category' => '',
    'subcategory' => '',
    'document_title' => '',
    'description' => '',
    'consent' => ''
];

$allowedCategories = [
    'COMM' => 'Regular Communications (COMM)',
    'LEG'  => 'Legislative Documents (LEG)',
    'FIN'  => 'Financial & Budgetary Submissions (FIN)'
];

$allowedGenders = [
    'Male' => 'Male',
    'Female' => 'Female'
];

$fieldErrors = $fieldErrors ?? [];
function osg_field_error(array $fieldErrors, string $key): string
{
    if (!isset($fieldErrors[$key])) return '';
    return '<p class="portal-error-text" role="alert">' . htmlspecialchars((string)$fieldErrors[$key], ENT_QUOTES, 'UTF-8') . '</p>';
}

$allowedSubcategories = osg_intake_subcategories();
$subcategoryLabels = osg_intake_subcategory_labels();

if ($_SERVER['REQUEST_METHOD'] === 'POST') {
    // 0. CSRF: the intake form posts a per-session token; cross-site forgeries rejected.
    portal_csrf_verify($_POST['csrf_token'] ?? null);

    // 0b. Per-IP throttle on the OTP-dispatching endpoint: the per-email limiter below
    // rotates with the victim's address, so the inbox-bombing and quota-exhaustion
    // defence needs a bucket keyed on the sender's own IP.
    if (!osg_rate_limit('submit', 8, 600)) {
        $errors[] = 'Too many submissions from your IP address. Please try again later.';
    }

    // 1. Anti-bot honeypot check
    if (!empty($_POST['website_hp'] ?? '')) {
        // Silent blackhole for bots
        sleep(2);
        header('Location: index.php?status=submitted');
        exit;
    }

    // 2. Extract and sanitize input
    $formData['full_name'] = trim((string)($_POST['full_name'] ?? ''));
    $formData['gender'] = trim((string)($_POST['gender'] ?? ''));
    $formData['email'] = trim((string)($_POST['email'] ?? ''));
    $formData['phone'] = trim((string)($_POST['phone'] ?? ''));
    $formData['submitter_type'] = trim((string)($_POST['submitter_type'] ?? ''));
    $formData['organization_name'] = trim((string)($_POST['organization_name'] ?? ''));
    $formData['category'] = trim((string)($_POST['category'] ?? ''));
    $formData['subcategory'] = trim((string)($_POST['subcategory'] ?? ''));
    $formData['document_title'] = trim((string)($_POST['document_title'] ?? ''));
    $formData['description'] = trim((string)($_POST['description'] ?? ''));
    $formData['consent'] = (($_POST['privacy_consent'] ?? '') === '1') ? '1' : '';
    $formData['privacy_consent'] = $formData['consent'];

    // 3. Validate against one server-side category and input contract.
    $validation = osg_validate_intake($formData);
    $cleanPhone = $validation['phone'];
    $formData['organization_name'] = $validation['organization_name'];
    $fieldErrors = $validation['errors'];
    $errors = array_merge($errors, array_values($validation['errors']));

    // 3b. Screen coherent request details with AI (Cloudflare primary, Gemini fallback) before storing or sending OTP.
    if (empty($errors)) {
        $aiScreen = osg_screen_intake_with_ai($formData, $allowedCategories, $subcategoryLabels);
        if (!$aiScreen['accepted']) {
            $screenReason = trim((string)($aiScreen['reason'] ?? ''));
            if ($screenReason === '') {
                $screenReason = 'Please enter a clear document title and description explaining your official request.';
            }
            $targetField = (string)($aiScreen['field'] ?? 'description');
            if (!in_array($targetField, ['document_title', 'description', 'category', 'subcategory', 'organization_name'], true)) {
                $targetField = 'description';
            }
            if ($targetField === 'organization_name' && $formData['submitter_type'] !== 'organization') {
                $targetField = 'description';
            }
            $fieldErrors[$targetField] = $screenReason;
            $errors[] = $screenReason;
        }
    }

    // 4. Rate limiting: Check recent unverified pending submissions from this email (max 5 per hour)
    if (empty($errors)) {
        try {
            $pdo = get_db();
            $rateStmt = $pdo->prepare(
                'SELECT COUNT(*) FROM pending_submissions WHERE email = ? AND created_at > DATE_SUB(NOW(), INTERVAL 1 HOUR)'
            );
            $rateStmt->execute([$formData['email']]);
            $recentCount = (int)$rateStmt->fetchColumn();

            if ($recentCount >= 5) {
                $errors[] = 'Too many verification attempts for this email address. Please try again after 1 hour.';
            }
        } catch (Throwable $ex) {
            error_log('[DB Error] Rate limit query failed: ' . $ex->getMessage());
            $errors[] = 'A system error occurred. Please try again later.';
        }
    }

    // 5. Create pending submission and dispatch OTP
    if (empty($errors)) {
        try {
            $pdo = get_db();
            $pdo->beginTransaction();

            $submissionId = bin2hex(random_bytes(16)); // 32-char hex token
            $otpCode = (string)random_int(100000, 999999);
            $otpHash = password_hash($otpCode, PASSWORD_DEFAULT);

            // Insert pending submission
            $subStmt = $pdo->prepare(
                'INSERT INTO pending_submissions (id, full_name, email, phone, gender, submitter_type, organization_name, document_title, category, subcategory, description, status, created_at)
                 VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, \'pending\', NOW())'
            );
            $subStmt->execute([
                $submissionId,
                $formData['full_name'],
                $formData['email'],
                $cleanPhone,
                $formData['gender'],
                $formData['submitter_type'],
                $formData['organization_name'] ?: null,
                $formData['document_title'],
                $formData['category'],
                $formData['subcategory'],
                $formData['description']
            ]);

            // Insert OTP record valid for 10 minutes
            $otpStmt = $pdo->prepare(
                'INSERT INTO otp_codes (submission_id, code_hash, expires_at, attempts, created_at)
                 VALUES (?, ?, DATE_ADD(NOW(), INTERVAL 10 MINUTE), 0, NOW())'
            );
            $otpStmt->execute([$submissionId, $otpHash]);

            $pdo->commit();

            // Dispatch verification email
            // The OTP lives in the email body only: subject lines propagate into mail
            // provider logs, desktop search indexes, and notification previews.
            $subject = 'Verify your email to complete your BTA OPSEC document registration';
            $html = '
            <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; color: #1e293b; line-height: 1.6;">
                <div style="background-color: #0f2a4a; padding: 20px; color: #ffffff; text-align: center;">
                    <h2 style="margin: 0; font-size: 1.25rem;">Bangsamoro Transition Authority</h2>
                    <p style="margin: 4px 0 0 0; font-size: 0.875rem; color: #cbd5e1;">Office of the Parliament Secretary (OPSEC)</p>
                </div>
                <div style="padding: 24px; border: 1px solid #cbd5e1; background-color: #ffffff;">
                    <p>Dear <strong>' . htmlspecialchars($formData['full_name'], ENT_QUOTES, 'UTF-8') . '</strong>,</p>
                    <p>Thank you for registering your document with the Office of the Parliament Secretary (OPSEC). To complete your registration and receive your official control number, please verify your email address using the one-time code below:</p>
                    <div style="margin: 24px 0; text-align: center;">
                        <span style="display: inline-block; font-family: monospace; font-size: 2rem; font-weight: bold; letter-spacing: 0.5rem; background-color: #f1f5f9; padding: 12px 24px; border: 1px solid #cbd5e1; border-radius: 6px; color: #0f2a4a;">
                            ' . htmlspecialchars($otpCode, ENT_QUOTES, 'UTF-8') . '
                        </span>
                    </div>
                    <p style="font-size: 0.875rem; color: #64748b;">This verification code is valid for <strong>10 minutes</strong>. Do not share this code with anyone.</p>
                    <hr style="border: none; border-top: 1px solid #e2e8f0; margin: 20px 0;">
                    <p style="font-size: 0.8125rem; color: #64748b;">If you did not initiate this document registration, you can safely ignore this email.</p>
                </div>
            </div>';

            $mailRes = send_brevo_mail($formData['email'], $formData['full_name'], $subject, $html);
            if (!$mailRes['success']) {
                // Clean up uncommitted/unreachable pending submission so failed sends do not leave orphans.
                try {
                    $pdo->prepare('DELETE FROM otp_codes WHERE submission_id = ?')->execute([$submissionId]);
                    $pdo->prepare('DELETE FROM pending_submissions WHERE id = ?')->execute([$submissionId]);
                } catch (Throwable $cleanupEx) {
                    error_log('[Submission Cleanup Warning] ' . $cleanupEx->getMessage());
                }
                // Details go to the server log only: provider diagnostics on the public
                // page leak the mail provider's error text to anonymous visitors.
                $mailErr = $mailRes['error'] ?? 'Unknown mail error';
                error_log('[Mail Warning] Verification email dispatch returned failure: ' . $mailErr);
                $errors[] = 'We could not deliver a verification email right now. Please check the address and try again, or contact the Records Section.';
            } else {
                $_SESSION['pending_token'] = $submissionId;
                // Dev-only OTP display: stored solely when the explicit config flag is on
                // (local thesis demos). Tunnel traffic appears as 127.0.0.1, so a REMOTE_ADDR
                // check cannot distinguish local from tunneled and is deliberately not used.
                // The temp file exists only under the same flag and is unlinked on verify.
                if (defined('ALLOW_DEV_OTP_DISPLAY') && ALLOW_DEV_OTP_DISPLAY === true) {
                    $_SESSION['dev_last_otp'] = $otpCode;
                    $devOtpPath = sys_get_temp_dir() . DIRECTORY_SEPARATOR . 'bta_dev_otp_' . $submissionId;
                    @file_put_contents($devOtpPath, $otpCode);
                    @chmod($devOtpPath, 0600);
                }
                header('Location: verify.php?token=' . urlencode($submissionId));
                exit;
            }

        } catch (Throwable $ex) {
            if ($pdo && $pdo->inTransaction()) {
                $pdo->rollBack();
            }
            error_log('[Submission Error] ' . $ex->getMessage());
            $errors[] = 'A server error occurred while processing your submission. Please try again.';
        }
    }
}
$activePage = 'index';
?>
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Submit Document - OPSEC Portal Public Intake</title>
    <link rel="icon" type="image/x-icon" href="favicon.ico">
    <link rel="stylesheet" href="css/portal.css?v=<?= filemtime(__DIR__ . '/css/portal.css') ?>">
</head>
<body>
    <a class="portal-skip-link" href="#main-content">Skip to main content</a>
    <header class="portal-header">
        <div class="portal-header-container">
            <img class="portal-brand-seal" src="assets/bta_logo.png" alt="Bangsamoro Parliament Official Seal" width="56" height="56">
            <div class="portal-brand">
                <span class="portal-brand-sub">Republic of the Philippines &bull; Bangsamoro Autonomous Region in Muslim Mindanao</span>
                <span class="portal-brand-title">Bangsamoro Transition Authority</span>
                <span class="portal-brand-subtitle">Office of the Parliament Secretary (OPSEC) &bull; Public Intake Portal</span>
            </div>
            <nav class="portal-nav" aria-label="Public Portal Navigation">
                <a href="index.php" class="portal-nav-link <?= ($activePage === 'index') ? 'active' : '' ?>"<?= ($activePage === 'index') ? ' aria-current="page"' : '' ?>>Submit Document</a>
                <a href="track.php" class="portal-nav-link <?= ($activePage === 'track') ? 'active' : '' ?>"<?= ($activePage === 'track') ? ' aria-current="page"' : '' ?>>Track Document</a>
            </nav>
        </div>
    </header>

    <main class="portal-main" id="main-content">
        <div class="portal-layout-wrapper">
            <div class="portal-layout-main">
                <section class="portal-card">
                    <div class="portal-stepper" aria-label="Intake Journey Progress">
                        <div class="portal-step-item active">
                            <span class="portal-step-num">1</span>
                            <span>Submit Details</span>
                        </div>
                        <div class="portal-step-item">
                            <span class="portal-step-num">2</span>
                            <span>Verify Email (OTP)</span>
                        </div>
                        <div class="portal-step-item">
                            <span class="portal-step-num">3</span>
                            <span>Track Online &amp; Receipt</span>
                        </div>
                        <div class="portal-step-item">
                            <span class="portal-step-num">4</span>
                            <span>Digital Document Release</span>
                        </div>
                    </div>

                    <div class="portal-card-header">
                        <h1 class="portal-card-title">Public Document Registration</h1>
                        <p class="portal-card-subtitle">
                            Register external correspondence, legislative measures, or official requests for chain-of-custody tracking by the BTA OPSEC Records Section.
                        </p>
                    </div>

            <?php if (($_GET['notice'] ?? '') === 'expired'): ?>
                <div class="portal-alert portal-alert-warning" role="alert">
                    <span class="portal-alert-title">Session Expired:</span>
                    Your verification session is no longer valid. Please submit your details again to receive a new one-time code.
                </div>
            <?php endif; ?>

            <?php if (!empty($errors)): ?>
                <div class="portal-alert portal-alert-danger" role="alert" id="form-error-summary" tabindex="-1">
                    <span class="portal-alert-title">Please review the following errors:</span>
                    <ul style="margin-left: 1.25rem; margin-top: 0.25rem;">
                        <?php foreach ($errors as $error): ?>
                            <li><?= htmlspecialchars($error, ENT_QUOTES, 'UTF-8') ?></li>
                        <?php endforeach; ?>
                    </ul>
                </div>
            <?php endif; ?>

            <form action="index.php" method="POST" id="intakeForm" novalidate>
                <!-- CSRF token -->
                <input type="hidden" name="csrf_token" value="<?= htmlspecialchars(portal_csrf_token(), ENT_QUOTES, 'UTF-8') ?>">

                <!-- Honeypot Field -->
                <div class="portal-hp" aria-hidden="true">
                    <label for="website_hp">Leave this field blank</label>
                    <input type="text" id="website_hp" name="website_hp" tabindex="-1" autocomplete="off">
                </div>

                <div class="portal-form-grid">
                    <div class="portal-form-section" style="display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 0.5rem;">
                        <h2 style="font-size: inherit; font-weight: inherit; color: inherit; margin: 0;">Requester Details</h2>
                        <button type="button" id="btn_clear_requester" class="portal-btn-utility" hidden>Clear saved details</button>
                    </div>
                    <!-- Row 1: Full Name & Gender -->
                    <div class="portal-col-6">
                        <div class="portal-form-group">
                            <label class="portal-label" for="full_name">
                                Full Name / Authorized Representative <span class="required">*</span>
                            </label>
                            <input type="text" id="full_name" name="full_name" class="portal-input"
                                   maxlength="150" required autocomplete="name" aria-describedby="full_name_help"
                                   value="<?= htmlspecialchars($formData['full_name'], ENT_QUOTES, 'UTF-8') ?>"
                                   placeholder="e.g. Juan Dela Cruz">
                            <p class="portal-help-text" id="full_name_help">Individual submitting the document or representing an organization.</p>
                            <?= osg_field_error($fieldErrors, 'full_name') ?>
                        </div>
                    </div>

                    <div class="portal-col-6">
                        <div class="portal-form-group">
                            <label class="portal-label" for="gender">
                                Requester Gender <span class="required">*</span>
                            </label>
                            <select id="gender" name="gender" class="portal-select" required aria-describedby="gender_help">
                                <option value="" <?= $formData['gender'] === '' ? 'selected' : '' ?>>Select gender</option>
                                <?php foreach ($allowedGenders as $val => $lbl): ?>
                                    <option value="<?= $val ?>" <?= $formData['gender'] === $val ? 'selected' : '' ?>>
                                        <?= htmlspecialchars($lbl, ENT_QUOTES, 'UTF-8') ?>
                                    </option>
                                <?php endforeach; ?>
                            </select>
                            <p class="portal-help-text" id="gender_help">Select Male or Female.</p>
                            <?= osg_field_error($fieldErrors, 'gender') ?>
                        </div>
                    </div>

                    <div class="portal-col-6">
                        <div class="portal-form-group">
                            <label class="portal-label" for="submitter_type">Submitting as <span class="required">*</span></label>
                            <select id="submitter_type" name="submitter_type" class="portal-select" required>
                                <option value="individual" <?= $formData['submitter_type'] === 'individual' ? 'selected' : '' ?>>Individual</option>
                                <option value="organization" <?= $formData['submitter_type'] === 'organization' ? 'selected' : '' ?>>Organization</option>
                            </select>
                        </div>
                    </div>
                    <div class="portal-col-6" id="organization_group" <?= $formData['submitter_type'] === 'organization' ? '' : 'hidden' ?>>
                        <div class="portal-form-group">
                            <label class="portal-label" for="organization_name">Organization name <span class="required">*</span></label>
                            <input type="text" id="organization_name" name="organization_name" class="portal-input" maxlength="190" value="<?= htmlspecialchars($formData['organization_name'], ENT_QUOTES, 'UTF-8') ?>" autocomplete="organization">
                            <?= osg_field_error($fieldErrors, 'organization_name') ?>
                        </div>
                    </div>

                    <!-- Row 2: Official Email & Mobile Phone -->
                    <div class="portal-col-6">
                        <div class="portal-form-group">
                            <label class="portal-label" for="email">
                                Official Email Address <span class="required">*</span>
                            </label>
                            <input type="email" id="email" name="email" class="portal-input"
                                   maxlength="190" required autocomplete="email" aria-describedby="email_help"
                                   value="<?= htmlspecialchars($formData['email'], ENT_QUOTES, 'UTF-8') ?>"
                                   placeholder="juan.delacruz@example.com">
                            <p class="portal-help-text" id="email_help">A 6-digit verification code and official tracking receipt will be sent here.</p>
                            <?= osg_field_error($fieldErrors, 'email') ?>
                        </div>
                    </div>

                    <div class="portal-col-6">
                        <div class="portal-form-group">
                            <label class="portal-label" for="phone">
                                Mobile Phone Number <span class="required">*</span>
                            </label>
                            <input type="tel" id="phone" name="phone" class="portal-input"
                                   maxlength="20" required autocomplete="tel" aria-describedby="phone_help"
                                   value="<?= htmlspecialchars($formData['phone'], ENT_QUOTES, 'UTF-8') ?>"
                                   placeholder="0917 123 4567">
                            <p class="portal-help-text" id="phone_help">Philippine mobile format (e.g. 0917 123 4567 or +63 917 123 4567).</p>
                            <?= osg_field_error($fieldErrors, 'phone') ?>
                        </div>
                    </div>

                    <h2 class="portal-form-section">Document Details</h2>

                    <!-- Row 3: Classification Category (Full Width) -->
                    <div class="portal-col-12">
                        <div class="portal-form-group">
                            <label class="portal-label" for="category">
                                Document Classification / Category <span class="required">*</span>
                            </label>
                            <select id="category" name="category" class="portal-select" required aria-describedby="category_help">
                                <option value="" <?= $formData['category'] === '' ? 'selected' : '' ?>>Select category</option>
                                <?php foreach ($allowedCategories as $code => $label): ?>
                                    <option value="<?= $code ?>" <?= $formData['category'] === $code ? 'selected' : '' ?>>
                                        <?= htmlspecialchars($label, ENT_QUOTES, 'UTF-8') ?>
                                    </option>
                                <?php endforeach; ?>
                            </select>
                            <p class="portal-help-text" id="category_help">
                                Choose COMM (Regular Communications), LEG (Legislative), or FIN (Financial).
                            </p>
                            <?= osg_field_error($fieldErrors, 'category') ?>
                        </div>
                    </div>

                    <div class="portal-col-12">
                        <div class="portal-form-group">
                            <label class="portal-label" for="subcategory">Specific document type <span class="required">*</span></label>
                            <select id="subcategory" name="subcategory" class="portal-select" required>
                                <option value="">Select a type</option>
                                <?php foreach ($allowedSubcategories[$formData['category']] ?? [] as $subcategory): ?>
                                    <option value="<?= htmlspecialchars($subcategory, ENT_QUOTES, 'UTF-8') ?>" <?= $formData['subcategory'] === $subcategory ? 'selected' : '' ?>><?= htmlspecialchars($subcategoryLabels[$subcategory] ?? $subcategory, ENT_QUOTES, 'UTF-8') ?></option>
                                <?php endforeach; ?>
                            </select>
                            <?= osg_field_error($fieldErrors, 'subcategory') ?>
                            <noscript><p class="portal-help-text">Choose a document category and submit the form to load the matching types.</p></noscript>
                        </div>
                    </div>

                    <!-- Row 4: Document Title / Subject (Full Width) -->
                    <div class="portal-col-12">
                        <div class="portal-form-group">
                            <label class="portal-label" for="document_title">
                                Document Title / Subject <span class="required">*</span>
                            </label>
                            <input type="text" id="document_title" name="document_title" class="portal-input"
                                   minlength="5" maxlength="255" required aria-describedby="document_title_help"
                                   value="<?= htmlspecialchars($formData['document_title'], ENT_QUOTES, 'UTF-8') ?>"
                                   placeholder="e.g. Formal Request for Legal Opinion on Parliamentary Bill No. 45">
                            <p class="portal-help-text" id="document_title_help">Brief, descriptive title or subject matter of the document.</p>
                            <?= osg_field_error($fieldErrors, 'document_title') ?>
                        </div>
                    </div>

                    <div class="portal-col-12">
                        <div class="portal-form-group">
                            <div style="display: flex; align-items: center; justify-content: space-between; flex-wrap: wrap; gap: 0.5rem; margin-bottom: 0.45rem;">
                                <label class="portal-label" for="description" style="margin-bottom: 0;">Request description <span class="required">*</span></label>
                                <button type="button" id="btn_clarify_text" class="portal-btn-utility" hidden>Clarify wording</button>
                            </div>
                            <textarea id="description" name="description" class="portal-textarea" minlength="30" maxlength="1000" rows="5" required aria-describedby="description_help" placeholder="e.g. Requesting an official endorsement from OPSEC for our barangay youth leadership seminar on December 20, 2026 in Cotabato City."><?= htmlspecialchars($formData['description'], ENT_QUOTES, 'UTF-8') ?></textarea>
                            <p class="portal-help-text" id="description_help">Include: (1) what document or action you need, (2) which office or group it is for, (3) the purpose, and (4) key dates or reference numbers (30-1,000 characters).</p>
                            <p class="portal-help-text" id="clarify_status" role="status" aria-live="polite" hidden></p>
                            <?= osg_field_error($fieldErrors, 'description') ?>
                        </div>
                    </div>

                    <!-- Row 5: Data Privacy Consent Checkbox -->
                    <div class="portal-col-12">
                        <div class="portal-checkbox-group">
                            <input type="checkbox" id="privacy_consent" name="privacy_consent" value="1"
                                   <?= $formData['consent'] === '1' ? 'checked' : '' ?> required>
                            <label for="privacy_consent" class="portal-checkbox-label">
                                <strong>Data Privacy Consent (RA 10173):</strong> I consent to the collection and processing of my contact information and document details solely for the purposes of public document tracking, verification, and status monitoring by the Bangsamoro Transition Authority - Office of the Parliament Secretary (OPSEC) in compliance with the Data Privacy Act of 2012.
                            </label>
                            <?= osg_field_error($fieldErrors, 'privacy_consent') ?>
                        </div>
                    </div>

                    <!-- Row 6: Submit Button -->
                    <div class="portal-col-12">
                        <button type="submit" class="portal-btn portal-btn-success portal-btn-block">
                            Submit Registration &amp; Proceed to Verification
                        </button>
                    </div>
                </div>
            </form>
        </section>
    </div>

    <aside class="portal-layout-sidebar" aria-label="Intake Information and Guidelines">
        <div class="portal-sidebar-card">
            <div class="portal-sidebar-title">
                <span>Before You Submit</span>
            </div>
            <ul class="portal-sidebar-list">
                <li>
                    <span class="portal-side-mark portal-side-mark-success">&#10003;</span>
                    <span><strong>Active Email Access:</strong> Needed immediately to verify your 6-digit one-time code and receive your receipt.</span>
                </li>
                <li>
                    <span class="portal-side-mark portal-side-mark-success">&#10003;</span>
                    <span><strong>Valid PH Mobile:</strong> Use an active 09XX or +63 9XX number for Records Section coordination.</span>
                </li>
                <li>
                    <span class="portal-side-mark portal-side-mark-success">&#10003;</span>
                    <span><strong>Instant Control Number:</strong> Issued once verified so you can monitor routing live online.</span>
                </li>
            </ul>
            <a href="track.php" class="portal-btn portal-btn-secondary portal-btn-block">
                Already Submitted? Track Status
            </a>
        </div>

        <div class="portal-sidebar-card">
            <div class="portal-sidebar-title">
                <span>Records Section &amp; Assistance</span>
            </div>
            <div class="portal-info-item">
                <span class="portal-info-label">Office:</span>
                Records Section &bull; BTA Parliament Building<br>
                Bangsamoro Government Center, Cotabato City
            </div>
            <div class="portal-info-item">
                <span class="portal-info-label">Operating Hours:</span>
                Monday to Friday: 8:00 AM to 5:00 PM PST<br>
                (Excluding official holidays)
            </div>
            <p class="portal-sidebar-text">
                For inquiries regarding tracking, routing verification, or document status, visit the OPSEC Records Section window during operating hours or contact the desk using the directory posted at the Parliament Building.
            </p>
        </div>
    </aside>
</div>
</main>

    <footer class="portal-footer">
        <div class="portal-footer-container">
            <div class="portal-footer-office">
                <strong>Records Section &bull; Office of the Parliament Secretary (OPSEC)</strong><br>
                Bangsamoro Transition Authority Parliament Building, Bangsamoro Government Center, Cotabato City<br>
                Office Hours: Monday to Friday, 8:00 AM to 5:00 PM PST
            </div>
            <div class="portal-footer-legal">
                Official Public Document Portal &bull; Processed in compliance with Republic Act No. 10173 (Data Privacy Act of 2012)
            </div>
        </div>
    </footer>

    <script>
    document.addEventListener('DOMContentLoaded', function() {
        var phoneInput = document.getElementById('phone');
        if (phoneInput) {
            function formatPhone(val) {
                var raw = val.trim();
                var hasPlus = raw.startsWith('+');
                var digits = raw.replace(/\D/g, '');

                if (hasPlus || digits.startsWith('63')) {
                    var sub = digits.startsWith('63') ? digits.slice(2) : digits;
                    var res = '+63';
                    if (sub.length > 0) res += ' ' + sub.slice(0, 3);
                    if (sub.length > 3) res += ' ' + sub.slice(3, 6);
                    if (sub.length > 6) res += ' ' + sub.slice(6, 10);
                    return res;
                } else if (digits.startsWith('09')) {
                    var res = digits.slice(0, 4);
                    if (digits.length > 4) res += ' ' + digits.slice(4, 7);
                    if (digits.length > 7) res += ' ' + digits.slice(7, 11);
                    return res;
                } else if (digits.startsWith('9')) {
                    digits = '0' + digits;
                    var res = digits.slice(0, 4);
                    if (digits.length > 4) res += ' ' + digits.slice(4, 7);
                    if (digits.length > 7) res += ' ' + digits.slice(7, 11);
                    return res;
                } else if (digits.length > 0) {
                    return digits.slice(0, 11);
                }
                return raw;
            }

            phoneInput.addEventListener('input', function() {
                var formatted = formatPhone(this.value);
                if (formatted !== this.value) {
                    this.value = formatted;
                }
            });

            if (phoneInput.value) {
                phoneInput.value = formatPhone(phoneInput.value);
            }
        }

        var errorSummary = document.getElementById('form-error-summary');
        if (errorSummary) {
            errorSummary.focus();
        }

        var intakeForm = document.getElementById('intakeForm');
        if (intakeForm) {
            var storageKey = 'osg_portal_requester_v1';
            var clearSavedBtn = document.getElementById('btn_clear_requester');
            var elName = document.getElementById('full_name');
            var elGender = document.getElementById('gender');
            var elEmail = document.getElementById('email');
            var elPhone = document.getElementById('phone');
            var elOrganization = document.getElementById('organization_name');
            var organizationGroup = document.getElementById('organization_group');
            var submitterType = document.getElementById('submitter_type');
            var categorySelect = document.getElementById('category');
            var subcategorySelect = document.getElementById('subcategory');
            var subcategoryOptions = <?= json_encode($allowedSubcategories, JSON_HEX_TAG | JSON_HEX_AMP | JSON_HEX_APOS | JSON_HEX_QUOT) ?>;
            var subcategoryNames = <?= json_encode($subcategoryLabels, JSON_HEX_TAG | JSON_HEX_AMP | JSON_HEX_APOS | JSON_HEX_QUOT) ?>;

            function updateOrganizationField() {
                var isOrganization = submitterType && submitterType.value === 'organization';
                if (organizationGroup) organizationGroup.hidden = !isOrganization;
                if (elOrganization) elOrganization.required = isOrganization;
            }

            function updateSubcategories(selected) {
                if (!categorySelect || !subcategorySelect) return;
                subcategorySelect.replaceChildren(new Option('Select a type', ''));
                (subcategoryOptions[categorySelect.value] || []).forEach(function(code) {
                    var option = new Option(subcategoryNames[code] || code, code);
                    option.selected = code === selected;
                    subcategorySelect.add(option);
                });
            }
            if (submitterType) submitterType.addEventListener('change', updateOrganizationField);
            if (categorySelect) categorySelect.addEventListener('change', function() { updateSubcategories(''); });
            updateOrganizationField();

            try {
                var rawSaved = window.localStorage.getItem(storageKey);
                if (rawSaved) {
                    var saved = JSON.parse(rawSaved);
                    if (saved && (saved.full_name || saved.email || saved.phone)) {
                        if (clearSavedBtn) clearSavedBtn.hidden = false;
                        if (elName && elEmail && elPhone &&
                            elName.value.trim() === '' && elEmail.value.trim() === '' && elPhone.value.trim() === '') {
                            if (saved.full_name) elName.value = saved.full_name;
                            if (elGender && (saved.gender === 'Male' || saved.gender === 'Female')) elGender.value = saved.gender;
                            if (saved.email) elEmail.value = saved.email;
                            if (saved.phone) elPhone.value = (typeof formatPhone === 'function') ? formatPhone(saved.phone) : saved.phone;
                        }
                    }
                }
            } catch (e) {}

            if (clearSavedBtn) {
                clearSavedBtn.addEventListener('click', function() {
                    try { window.localStorage.removeItem(storageKey); } catch (e) {}
                    if (elName) elName.value = '';
                    if (elGender) elGender.value = '';
                    if (elEmail) elEmail.value = '';
                    if (elPhone) elPhone.value = '';
                    clearSavedBtn.hidden = true;
                    if (elName) elName.focus();
                });
            }

            function clearFieldError(el) {
                if (!el) return;
                el.removeAttribute('aria-invalid');
                var container = el.closest('.portal-form-group, .portal-col-12');
                if (!container) return;
                var prev = container.querySelector('.portal-field-error');
                if (prev) prev.remove();
            }

            function setFieldError(el, msg) {
                if (!el) return;
                el.setAttribute('aria-invalid', 'true');
                var container = el.closest('.portal-form-group, .portal-col-12');
                if (!container) return;
                var prev = container.querySelector('.portal-field-error');
                if (prev) prev.remove();
                var err = document.createElement('p');
                err.className = 'portal-field-error';
                err.textContent = msg;
                container.appendChild(err);
            }

            ['full_name', 'email', 'phone', 'organization_name', 'document_title', 'description', 'privacy_consent'].forEach(function(id) {
                var el = document.getElementById(id);
                if (el) {
                    el.addEventListener(el.type === 'checkbox' ? 'change' : 'input', function() {
                        clearFieldError(el);
                    });
                }
            });

            var btnClarify = document.getElementById('btn_clarify_text');
            var clarifyStatus = document.getElementById('clarify_status');
            if (btnClarify) {
                btnClarify.hidden = false;
                btnClarify.addEventListener('click', function() {
                    if (btnClarify.disabled) return;
                    var docTitle = document.getElementById('document_title');
                    var description = document.getElementById('description');
                    var csrfInput = intakeForm.querySelector('input[name="csrf_token"]');
                    var draftTitle = docTitle ? docTitle.value.trim() : '';
                    var draftDesc = description ? description.value.trim() : '';

                    if ((draftTitle + draftDesc).length < 10) {
                        if (clarifyStatus) {
                            clarifyStatus.textContent = 'Enter a brief draft title or description first so we can clarify your wording.';
                            clarifyStatus.hidden = false;
                        }
                        if (description) description.focus();
                        return;
                    }

                    btnClarify.disabled = true;
                    btnClarify.textContent = 'Clarifying...';
                    if (clarifyStatus) {
                        clarifyStatus.textContent = 'Refining your title and description...';
                        clarifyStatus.hidden = false;
                    }

                    fetch('api/clarify_text.php', {
                        method: 'POST',
                        headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                        body: JSON.stringify({
                            csrf_token: csrfInput ? csrfInput.value : '',
                            category: categorySelect ? categorySelect.value : '',
                            subcategory: subcategorySelect ? subcategorySelect.value : '',
                            organization_name: elOrganization ? elOrganization.value.trim() : '',
                            document_title: draftTitle,
                            description: draftDesc
                        })
                    })
                    .then(function(resp) {
                        return resp.json().catch(function() {
                            return { ok: false, message: 'Unable to clarify wording right now. Please continue editing manually.' };
                        });
                    })
                    .then(function(data) {
                        if (data && data.ok) {
                            if (docTitle && data.title) {
                                docTitle.value = data.title;
                                clearFieldError(docTitle);
                            }
                            if (description && data.description) {
                                description.value = data.description;
                                clearFieldError(description);
                            }
                        }
                        if (clarifyStatus) {
                            clarifyStatus.textContent = (data && data.message)
                                ? data.message
                                : 'Unable to clarify wording right now. Please continue editing manually.';
                            clarifyStatus.hidden = false;
                        }
                    })
                    .catch(function() {
                        if (clarifyStatus) {
                            clarifyStatus.textContent = 'Unable to reach the text helper right now. Please continue editing manually.';
                            clarifyStatus.hidden = false;
                        }
                    })
                    .finally(function() {
                        btnClarify.disabled = false;
                        btnClarify.textContent = 'Clarify wording';
                    });
                });
            }

            intakeForm.addEventListener('submit', function(e) {
                if (intakeForm.dataset.busy) {
                    e.preventDefault();
                    return;
                }
                var fullName = document.getElementById('full_name');
                var email = document.getElementById('email');
                var phone = document.getElementById('phone');
                var docTitle = document.getElementById('document_title');
                var description = document.getElementById('description');
                var organizationName = document.getElementById('organization_name');
                var consent = document.getElementById('privacy_consent');
                var gender = document.getElementById('gender');
                var firstInvalid = null;

                [fullName, email, phone, organizationName, gender, subcategorySelect, docTitle, description, consent].forEach(clearFieldError);

                if (fullName && fullName.value.trim() === '') {
                    setFieldError(fullName, 'Please enter your full name.');
                    firstInvalid = firstInvalid || fullName;
                }
                if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email.value.trim())) {
                    setFieldError(email, 'Please enter a valid email address.');
                    firstInvalid = firstInvalid || email;
                }
                if (phone) {
                    var cleanPhone = phone.value.replace(/[\s\-]/g, '');
                    if (!/^(09\d{9}|\+639\d{9})$/.test(cleanPhone)) {
                        setFieldError(phone, 'Enter a valid Philippine mobile number (0917 123 4567 or +63 917 123 4567).');
                        firstInvalid = firstInvalid || phone;
                    }
                }
                if (submitterType && submitterType.value === 'organization' && organizationName && organizationName.value.trim() === '') {
                    setFieldError(organizationName, 'Enter the organization name.');
                    firstInvalid = firstInvalid || organizationName;
                }
                if (gender && !gender.value) {
                    setFieldError(gender, 'Select your gender.');
                    firstInvalid = firstInvalid || gender;
                }
                if (subcategorySelect && !subcategorySelect.value) {
                    setFieldError(subcategorySelect, 'Select the specific document type.');
                    firstInvalid = firstInvalid || subcategorySelect;
                }
                if (docTitle && docTitle.value.trim().length < 5) {
                    setFieldError(docTitle, 'Enter a title with at least 5 characters.');
                    firstInvalid = firstInvalid || docTitle;
                }
                if (description && description.value.trim().length < 30) {
                    setFieldError(description, 'Enter a description with at least 30 characters.');
                    firstInvalid = firstInvalid || description;
                }
                if (consent && !consent.checked) {
                    setFieldError(consent, 'You must agree to the Data Privacy Act (RA 10173) consent statement.');
                    firstInvalid = firstInvalid || consent;
                }

                if (firstInvalid) {
                    e.preventDefault();
                    firstInvalid.focus();
                    return;
                }

                try {
                    window.localStorage.setItem(storageKey, JSON.stringify({
                        full_name: fullName ? fullName.value.trim() : '',
                        gender: elGender ? elGender.value : '',
                        email: email ? email.value.trim() : '',
                        phone: phone ? phone.value.trim() : '',
                        organization_name: elOrganization ? elOrganization.value.trim() : ''
                    }));
                } catch (err) {}

                intakeForm.dataset.busy = '1';
                var btn = intakeForm.querySelector('button[type="submit"]');
                if (btn) {
                    btn.disabled = true;
                    btn.textContent = 'Submitting...';
                }
            });
        }
    });
    </script>
</body>
</html>

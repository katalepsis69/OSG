<?php
declare(strict_types=1);

require_once __DIR__ . '/mail.php';
require_once __DIR__ . '/public_status.php';

/**
 * Sends queued or retryable private release emails immediately or via cron.
 * Must be called only after the caller's transaction commits so Brevo latency
 * never holds database locks or stalls status updates.
 *
 * @return array{accepted: int, failed: int}
 */
function osg_dispatch_release_deliveries(PDO $pdo, ?int $documentId = null, ?callable $mailer = null): array
{
    $sendMail = $mailer ?? static fn(string $to, string $name, string $subject, string $html): array => send_brevo_mail($to, $name, $subject, $html);
    $releaseTtlHours = osg_release_token_ttl_hours();
    $releaseBase = defined('PORTAL_BASE_URL') ? rtrim(PORTAL_BASE_URL, '/') : 'https://portal.bta-osg.gov.ph';

    $pdo->beginTransaction();
    try {
        $sql = "SELECT rd.id, rd.document_id, rd.file_id, rd.recipient_email, rd.attempts,
                d.control_number, d.document_title, COALESCE(d.requester_name, r.full_name) AS requester_name
            FROM release_deliveries rd
            JOIN documents d ON d.id = rd.document_id
            JOIN requesters r ON r.id = d.requester_id
            JOIN release_files f ON f.id = rd.file_id AND f.is_current = 1
            WHERE d.public_status = 'Ready for Release'
              AND COALESCE(d.is_restricted, 0) = 0
              AND ((rd.status IN ('queued', 'failed') AND rd.attempts < 5)
               OR (rd.status = 'sending' AND rd.updated_at < DATE_SUB(NOW(), INTERVAL 15 MINUTE)))";
        $params = [];
        if ($documentId !== null) {
            $sql .= ' AND rd.document_id = ?';
            $params[] = $documentId;
        }
        $sql .= ' ORDER BY rd.id LIMIT 50 FOR UPDATE SKIP LOCKED';
        $stmt = $pdo->prepare($sql);
        $stmt->execute($params);
        $releaseRows = $stmt->fetchAll();

        $claimDelivery = $pdo->prepare("UPDATE release_deliveries SET status = 'sending', attempts = attempts + 1, updated_at = NOW() WHERE id = ?");
        $revokeOld = $pdo->prepare('UPDATE release_tokens SET revoked_at = NOW() WHERE document_id = ? AND file_id = ? AND consumed_at IS NULL AND revoked_at IS NULL');
        $insertToken = $pdo->prepare('INSERT INTO release_tokens (token_hash, document_id, file_id, recipient_email, expires_at) VALUES (?, ?, ?, ?, DATE_ADD(NOW(), INTERVAL ? HOUR))');

        $jobs = [];
        foreach ($releaseRows as $row) {
            $rawToken = bin2hex(random_bytes(32));
            $revokeOld->execute([(int)$row['document_id'], (int)$row['file_id']]);
            $insertToken->execute([hash('sha256', $rawToken), (int)$row['document_id'], (int)$row['file_id'], (string)$row['recipient_email'], $releaseTtlHours]);
            $claimDelivery->execute([(int)$row['id']]);
            $row['token'] = $rawToken;
            $row['link'] = $releaseBase . '/download.php?token=' . rawurlencode($rawToken);
            $jobs[] = $row;
        }
        $pdo->commit();
    } catch (Throwable $ex) {
        if ($pdo->inTransaction()) {
            $pdo->rollBack();
        }
        throw $ex;
    }

    $accepted = 0;
    $failed = 0;
    foreach ($jobs as $job) {
        $link = htmlspecialchars((string)$job['link'], ENT_QUOTES, 'UTF-8');
        $name = htmlspecialchars((string)$job['requester_name'], ENT_QUOTES, 'UTF-8');
        $control = htmlspecialchars((string)$job['control_number'], ENT_QUOTES, 'UTF-8');
        $title = htmlspecialchars((string)$job['document_title'], ENT_QUOTES, 'UTF-8');
        $html = '<div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; color: #1e293b; line-height: 1.6;">'
            . '<div style="background-color: #0f2a4a; padding: 20px; color: #ffffff; text-align: center;">'
            . '<h2 style="margin: 0; font-size: 1.25rem;">Bangsamoro Transition Authority</h2>'
            . '<p style="margin: 4px 0 0 0; font-size: 0.875rem; color: #cbd5e1;">Office of the Secretary-General</p>'
            . '</div>'
            . '<div style="padding: 24px; border: 1px solid #cbd5e1; background-color: #ffffff;">'
            . '<h3 style="color: #0f2a4a; margin-top: 0;">Official Document Copy Ready</h3>'
            . '<p>Dear <strong>' . $name . '</strong>,</p>'
            . '<p>Your requested official copy for <strong>' . $control . '</strong> (' . $title . ') is now ready.</p>'
            . '<p style="margin: 24px 0; text-align: center;">'
            . '<a href="' . $link . '" style="display: inline-block; background-color: #146a3d; color: #ffffff; padding: 12px 24px; text-decoration: none; border-radius: 6px; font-weight: bold;">Open Official Copy (Print or Download PDF)</a>'
            . '</p>'
            . '<p style="font-size: 0.9rem; color: #475569;">This private link expires in ' . (int)$releaseTtlHours . ' hours and unlocks a 15-minute session in your browser where you can both print and download the PDF. Once opened, the link cannot be reused on another device.</p>'
            . '<hr style="border: none; border-top: 1px solid #e2e8f0; margin: 20px 0;">'
            . '<p style="font-size: 0.8125rem; color: #94a3b8;">This message confirms mail provider acceptance for the verified requester email on file.</p>'
            . '</div></div>';
        $mail = $sendMail((string)$job['recipient_email'], (string)$job['requester_name'], 'Official release copy: ' . (string)$job['control_number'], $html);
        if (!empty($mail['success'])) {
            $upd = $pdo->prepare("UPDATE release_deliveries SET status = 'accepted', provider_message_id = ?, accepted_at = NOW(), updated_at = NOW(), last_error = NULL WHERE id = ?");
            $upd->execute([substr((string)($mail['message_id'] ?? ''), 0, 190), (int)$job['id']]);
            $accepted++;
        } else {
            $pdo->prepare('UPDATE release_tokens SET revoked_at = NOW() WHERE token_hash = ?')->execute([hash('sha256', (string)$job['token'])]);
            $pdo->prepare("UPDATE release_deliveries SET status = 'failed', last_error = ?, updated_at = NOW() WHERE id = ?")->execute([substr((string)($mail['error'] ?? 'Mail provider failed'), 0, 255), (int)$job['id']]);
            $failed++;
        }
    }

    return ['accepted' => $accepted, 'failed' => $failed];
}

/**
 * Builds the HTML email body for a prohibited / restricted document notice.
 */
function osg_build_prohibited_notice_email(string $name, string $controlNumber, string $title, string $notice, string $trackUrl): string
{
    $safeNotice = htmlspecialchars(osg_public_restricted_notice($notice), ENT_QUOTES, 'UTF-8');
    return '<div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; color: #1e293b; line-height: 1.6;">'
        . '<div style="background-color: #0f2a4a; padding: 20px; color: #ffffff; text-align: center;">'
        . '<h2 style="margin: 0; font-size: 1.25rem;">Bangsamoro Transition Authority</h2>'
        . '<p style="margin: 4px 0 0 0; font-size: 0.875rem; color: #cbd5e1;">Office of the Secretary-General</p>'
        . '</div>'
        . '<div style="padding: 24px; border: 1px solid #cbd5e1; background-color: #ffffff;">'
        . '<h3 style="color: #b91c1c; margin-top: 0;">Notice: Restricted / Prohibited Document</h3>'
        . '<p>Dear <strong>' . htmlspecialchars($name, ENT_QUOTES, 'UTF-8') . '</strong>,</p>'
        . '<p>We reviewed your request with Control Number <strong>' . htmlspecialchars($controlNumber, ENT_QUOTES, 'UTF-8') . '</strong> (' . htmlspecialchars($title, ENT_QUOTES, 'UTF-8') . ').</p>'
        . '<div style="margin: 20px 0; padding: 16px; background-color: #fef2f2; border-left: 4px solid #b91c1c; border-radius: 4px;">'
        . '<p style="margin: 0 0 6px 0; font-size: 0.85rem; font-weight: bold; color: #b91c1c;">RESTRICTION NOTICE</p>'
        . '<p style="margin: 0; color: #1e293b;">' . $safeNotice . '</p>'
        . '</div>'
        . '<p>No digital copy can be issued for restricted or prohibited records. If you believe this request requires official review, please contact the Office of the Secretary-General Records Section.</p>'
        . '<p style="margin: 24px 0; text-align: center;">'
        . '<a href="' . htmlspecialchars($trackUrl, ENT_QUOTES, 'UTF-8') . '" style="display: inline-block; background-color: #0f2a4a; color: #ffffff; padding: 10px 20px; text-decoration: none; border-radius: 4px; font-weight: bold;">View Document Status</a>'
        . '</p>'
        . '</div></div>';
}

/**
 * Immediately notifies the verified requester when a document is marked Restricted/Prohibited
 * and Rejected, marking the milestone notified on success or leaving it for cron retry on failure.
 */
function osg_dispatch_prohibited_notice(PDO $pdo, int $documentId, ?callable $mailer = null): bool
{
    $sendMail = $mailer ?? static fn(string $to, string $name, string $subject, string $html): array => send_brevo_mail($to, $name, $subject, $html);

    $pdo->beginTransaction();
    try {
        $stmt = $pdo->prepare(
            "SELECT pm.id AS milestone_id, d.control_number, d.document_title, d.public_notice,
                    COALESCE(d.requester_name, r.full_name) AS full_name,
                    COALESCE(d.requester_email, r.email) AS email
             FROM public_milestones pm
             JOIN documents d ON d.id = pm.document_id
             JOIN requesters r ON r.id = d.requester_id
             WHERE pm.document_id = ? AND pm.public_status = 'Rejected'
               AND COALESCE(d.is_restricted, 0) = 1
               AND pm.notified_at IS NULL
             ORDER BY pm.id DESC LIMIT 1 FOR UPDATE SKIP LOCKED"
        );
        $stmt->execute([$documentId]);
        $row = $stmt->fetch();
        if (!$row) {
            $pdo->commit();
            return false;
        }
        // Claim the milestone inside the lock before the Brevo call so cron cannot send a duplicate.
        $pdo->prepare('UPDATE public_milestones SET notified_at = NOW(), notification_attempts = notification_attempts + 1 WHERE id = ?')
            ->execute([(int)$row['milestone_id']]);
        $pdo->commit();
    } catch (Throwable $ex) {
        if ($pdo->inTransaction()) {
            $pdo->rollBack();
        }
        throw $ex;
    }

    $trackBase = defined('PORTAL_BASE_URL') ? rtrim(PORTAL_BASE_URL, '/') : 'https://portal.bta-osg.gov.ph';
    $controlNumber = (string)$row['control_number'];
    $trackUrl = $trackBase . '/track.php?cn=' . urlencode($controlNumber);
    $subject = 'Restricted Document Notice: ' . $controlNumber . ' - BTA OSG';
    $html = osg_build_prohibited_notice_email(
        (string)$row['full_name'],
        $controlNumber,
        (string)$row['document_title'],
        (string)($row['public_notice'] ?? ''),
        $trackUrl
    );

    $res = $sendMail((string)$row['email'], (string)$row['full_name'], $subject, $html);
    if (!empty($res['success'])) {
        return true;
    }
    $errMsg = substr((string)($res['error'] ?? 'Unknown send error'), 0, 255);
    $pdo->prepare('UPDATE public_milestones SET notified_at = NULL, last_error = ? WHERE id = ?')
        ->execute([$errMsg, (int)$row['milestone_id']]);
    return false;
}

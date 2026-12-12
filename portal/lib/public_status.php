<?php
declare(strict_types=1);

/**
 * Public projection transition guard. Repeated status values are idempotent;
 * every different value must follow the desktop workflow's public order.
 */
function osg_public_status_can_transition(string $from, string $to): bool
{
    $from = trim($from);
    $to = trim($to);
    if ($from === '' || $to === '') {
        return false;
    }
    if ($from === $to) {
        return true;
    }

    return match ($from) {
        'Received' => $to === 'Under Review',
        'Under Review' => in_array($to, ['Approved', 'Rejected'], true),
        'Approved' => $to === 'For Processing' || $to === 'Under Review',
        'For Processing' => in_array($to, ['Ready for Release', 'Under Review'], true),
        'Ready for Release' => $to === 'Under Review',
        'Rejected', 'Cancelled' => false,
        default => false,
    };
}

/** Private release links expire 48 hours after they are issued. */
function osg_release_token_ttl_hours(): int
{
    return defined('RELEASE_TOKEN_TTL_HOURS') ? max(1, (int)RELEASE_TOKEN_TTL_HOURS) : 48;
}

/**
 * Ordered revision gate. A revision older than the stored one is always
 * refused; the next revision is accepted; a matching revision is a repeat.
 */
function osg_public_revision_state(int $storedRevision, int $incomingRevision): string
{
    if ($incomingRevision <= 0) return 'invalid';
    if ($incomingRevision < $storedRevision) return 'stale';
    if ($incomingRevision === $storedRevision) return 'repeat';
    if ($incomingRevision === $storedRevision + 1) return 'next';
    return 'gap';
}

/** An optional expected previous status must match the stored status exactly. */
function osg_previous_status_matches(string $expected, string $current): bool
{
    return trim($expected) === '' || trim($expected) === trim($current);
}

/** A revision repeat is only safe when it carries the same public status. */
function osg_public_revision_repeat_matches(int $storedRevision, int $incomingRevision, string $storedStatus, string $incomingStatus): bool
{
    return osg_public_revision_state($storedRevision, $incomingRevision) === 'repeat'
        && trim($storedStatus) === trim($incomingStatus);
}

/** Default safe external message for restricted or prohibited documents. */
function osg_public_restricted_notice(string $notice = ''): string
{
    $clean = trim(preg_replace('/\s+/', ' ', $notice) ?? '');
    if ($clean === '') {
        return 'The requested document is classified as restricted or prohibited from public release.';
    }
    return mb_substr($clean, 0, 255);
}

/**
 * Grants a 15-minute browser session window after a one-use release token is consumed
 * so the requester can both print and download their official copy without the second
 * action failing with 410 Gone, while forwarded links remain immediately invalid.
 *
 * @param array<string, mixed> $session
 */
function osg_grant_release_session(array &$session, string $tokenHash, int $fileId, string $storedName, string $controlNumber, int $now): void
{
    if (!isset($session['release_grants']) || !is_array($session['release_grants'])) {
        $session['release_grants'] = [];
    }
    $session['release_grants'][$tokenHash] = [
        'file_id' => $fileId,
        'stored_name' => $storedName,
        'control_number' => $controlNumber,
        'expires_at' => $now + 900,
    ];
}

/**
 * Reads an active 15-minute release session grant for the given token hash.
 *
 * @param array<string, mixed> $session
 * @return array{file_id: int, stored_name: string, control_number: string, expires_at: int}|null
 */
function osg_read_release_session(array $session, string $tokenHash, int $now): ?array
{
    $grant = $session['release_grants'][$tokenHash] ?? null;
    if (!is_array($grant)) {
        return null;
    }
    $expiresAt = (int)($grant['expires_at'] ?? 0);
    if ($expiresAt <= $now) {
        return null;
    }
    return [
        'file_id' => (int)($grant['file_id'] ?? 0),
        'stored_name' => (string)($grant['stored_name'] ?? ''),
        'control_number' => (string)($grant['control_number'] ?? ''),
        'expires_at' => $expiresAt,
    ];
}

/**
 * Computes the 5-stage public tracking progress model for track.php.
 *
 * @return array{percent: int, active_index: int, stopped: bool, stop_label: string, steps: list<array{label: string, state: string}>}
 */
function osg_public_progress_steps(string $publicStatus, bool $isRestricted = false): array
{
    $labels = ['Received', 'Under Review', 'Approved', 'For Processing', 'Ready for Release'];
    $normalized = trim($publicStatus);
    $stopped = in_array($normalized, ['Rejected', 'Cancelled'], true);

    if ($stopped) {
        $stopIndex = 1;
        $steps = [];
        foreach ($labels as $idx => $label) {
            if ($idx < $stopIndex) {
                $state = 'complete';
            } elseif ($idx === $stopIndex) {
                $state = 'stopped';
            } else {
                $state = 'upcoming';
            }
            $steps[] = ['label' => $label, 'state' => $state];
        }
        return [
            'percent' => 40,
            'active_index' => $stopIndex,
            'stopped' => true,
            'stop_label' => $isRestricted ? 'Restricted / Prohibited' : $normalized,
            'steps' => $steps,
        ];
    }

    $activeIndex = match ($normalized) {
        'Received' => 0,
        'Under Review' => 1,
        'Approved' => 2,
        'For Processing' => 3,
        'Ready for Release' => 4,
        default => 0,
    };

    $steps = [];
    foreach ($labels as $idx => $label) {
        if ($idx < $activeIndex || ($activeIndex === 4 && $idx === 4)) {
            $state = 'complete';
        } elseif ($idx === $activeIndex) {
            $state = 'current';
        } else {
            $state = 'upcoming';
        }
        $steps[] = ['label' => $label, 'state' => $state];
    }

    return [
        'percent' => ($activeIndex + 1) * 20,
        'active_index' => $activeIndex,
        'stopped' => false,
        'stop_label' => '',
        'steps' => $steps,
    ];
}

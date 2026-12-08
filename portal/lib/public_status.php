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

-- Add the administrative cancellation projection without rewriting old milestones.
ALTER TABLE documents
    MODIFY public_status ENUM('Received', 'Under Review', 'For Processing', 'Approved', 'Ready for Release', 'Rejected', 'Cancelled') NOT NULL DEFAULT 'Received';

ALTER TABLE public_milestones
    MODIFY public_status ENUM('Received', 'Under Review', 'For Processing', 'Approved', 'Ready for Release', 'Rejected', 'Cancelled') NOT NULL;

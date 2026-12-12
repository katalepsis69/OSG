# BTA OPSEC Document Tracking & Monitoring System

Parliamentary document tracking, routing, archival, and public intake system for the Office of the Parliament Secretary (OPSEC), Bangsamoro Transition Authority Parliament.

## Overview

The system coordinates internal document handling across office desks alongside an online public portal for external submissions and status tracking.

### Desktop Application (Windows)

- **RFID Badge Sign-In:** Authenticates staff with USB RFID smart card badges and enforces role-based access across the Secretary-General executive desk and four operational sections (Records Section, Secretariat, Legislative Section, and Finance Section) within OPSEC.
- **Document Registry & Coding:** Registers Regular Communication, Legislative, and Finance records with automatic sequential document codes, attached soft copies, and section assignment.
- **Validation & Restrictions:** Allows desk staff to validate and verify submissions before executive review and flag confidential or prohibited documents so restricted records cannot be uploaded or released to external requesters.
- **Routing, Directives & Executive Decisions:** Tracks inter-office custody handoffs, target deadlines, Secretary-General directives, revisions, approvals, rejections, and section approval notifications.
- **Physical Storage & Audit Trail:** Records cabinet, shelf, and box storage locations and logs actions in an append-only audit trail.
- **Offline Support & Updates:** Continues operating during network interruptions and syncs queued changes when the connection returns, with built-in update checks against GitHub Releases.

### Public Intake & Tracking Portal

- **Online Submission:** Lets citizens and organizations submit requests with email one-time code verification and automated pre-screening before entering the office queue.
- **Five-Stage Progress Tracker:** Displays public tracking milestones (`Received`, `Under Review`, `Approved`, `For Processing`, and `Ready for Release`) along with restriction notices when applicable.
- **Private Release Delivery:** Sends verified requesters a one-use email link to view, print, or download approved PDF documents within a limited viewing window without exposing files on public tracking pages.

## Downloads

Packaged Windows releases and release notes are published on the [Releases](https://github.com/katalepsis69/OSG/releases) page.

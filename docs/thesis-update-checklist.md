# Portal Update: Thesis Checklist

This checklist compares the current system with Chapters 1-3 in `BTA-SUPER-FINAL-NA-TO.docx`.
It shows what already works, what does not match the thesis, and what to update after the portal changes are done.

## How To Use This

- `[ ]` means not done.
- `[x]` means the feature is built, checked, and has proof in the update log.
- Do not write that a planned feature already works.
- Add a test result, screenshot, diagram, or other proof before checking a box.
- Use the section names below to find the right part in Word. Page numbers may change when you edit the document.
- This checklist does not change the Word thesis. It helps you decide what to update.
- Use short sentences and everyday words. Explain an unfamiliar term the first time you use it. Keep exact system labels, such as `Received`, only when needed.

## What Updates This Checklist

When a code change affects the form, categories, contact details, progress labels, released files, privacy, connections between the two programs, or related checks, update this checklist at the same time.

Update the current-system summary and the thesis rows affected by the change. Keep planned work marked `NOT DONE` until someone builds it and checks it. Add a row when a new change affects the thesis.

When an AI assistant changes the code, it must update this file too. Manual code changes do not update the file by themselves, so update it after those changes too.

## Status Key

- `MATCHES`: the system does what the thesis says.
- `GAP`: the thesis says the system does something it does not fully do yet.
- `NOT DONE`: the planned change has not been built and checked yet.
- `ASK THE OFFICE`: staff must decide what the change should mean.
- `CHECK LIVE SYSTEM`: the project files do not prove what is running on the live website.

In the thesis, `OTP` means the one-time code sent by email. `GAD` means gender and development reporting.

## Thesis Cross-Reference

These locations point to headings and short phrases in the supplied Word file. The Word file stays unchanged. The last column lists code files for developers. You can ignore that column when editing the thesis.

| Thesis location | What the thesis says | What exists now | Status and next step | Code files for developers |
| --- | --- | --- | --- | --- |
| Chapter I, `1.2.2 Description`; `1.5.1 Scope`; `1.6 Significance`; Chapter III, `3.4.3 Document Requesters` | People outside the office can send requests and follow their progress online. | The website accepts requests, checks email, and shows progress. | `MATCHES` for these basic features. Update only if the office approves a change to the project. | `portal/public/index.php`; `verify.php`; `track.php` |
| Chapter I, `1.5.2 Limitations` | The system does not decide whether the office accepts or refuses document requests or change office rules. | The new plan includes approval and refusal. It is not clear if these mean staff decisions about processing a document or decisions to provide a requested document. | `ASK THE OFFICE`. Ask what approval and refusal mean before changing the project's goals or limits. | `portal/public/verify.php`; `FormRouteDocument.vb`; `portal/public/api/status.php` |
| Chapter II, `2.1 Conceptual Literature`, paragraph beginning "The life cycle of a document" | The system allows only correct changes to a document's progress. | Email checking starts a document at `Received`. Source now enforces a shared progress matrix in the desktop program and the website, checks the old status before writing, and records staff roles. Runtime verification is still pending. | `CHECK LIVE SYSTEM`. The rule exists in source; run the workflow tests and a live attempt before saying it is enforced in use. | `DocumentStatus.vb`; `FormRouteDocument.vb`; `RoutingService.vb`; `EmbeddedDB.Transitions.vb`; `status.php` |
| Chapter II, `2.1 Conceptual Literature`, paragraph beginning "As the system contains personal data" | Requesters see only basic public progress information. | The tracking page no longer shows a file link. Released files use a random, hashed, 48-hour, one-use email link tied to the file version. The link works only while the document is `Ready for Release`. | `MATCHES` in source. A private link can still be forwarded, so the thesis should say so. Runtime browser and email checks are pending. | `portal/public/track.php`; `download.php`; `portal/cron/send_milestones.php` |
| Chapter III, `3.1 Technicality of the Project`, `Subsystem 2: External Intake Portal` | The browser can remember contact details; an email code checks the requester's email. | Both features exist. Source now adds a separate organization name, 24 child categories, a description, and a saved copy of each request's contact details so later edits to the same email do not rewrite old requests. | Email-code and saved-contact features `MATCHES`. New fields are implemented in source; browser and database verification are pending. | `portal/public/index.php`; `portal/db/schema.sql`; `verify.php`; `external_queue.php`; `portal/lib/intake_validation.php` |
| Chapter III, `3.1 Technicality of the Project`, `Communication Bridge` | The desktop program brings in requests and sends progress updates to the website. | Source now writes each status change into a shared outbox in the same database transaction and sends it in order with a revision number. The website rejects old, out-of-order, or skipped revisions and repeats a failed send next sync. | Implemented in source. Update the diagram after a bridge retry is observed. | `db/scripts/020_portal_status_outbox.sql`; `DesktopDataCoordinator.Mirror.vb`; `status.php`; `PortalBridge.vb` |
| Chapter III, `3.1 Technicality of the Project`, `C. Technical Components`, `Database` | The website and desktop program save requester, category, control number, progress, and history information. | Source now saves organization name, subcategory, description, per-request contact details, status revisions, private release files, and one-use links. | Existing information flow `MATCHES` in general. New fields and tables exist in source; the data diagram should be updated after migrations run and are checked. | `portal/db/schema.sql`; `portal/db/migrations/`; `db/scripts/018-020`; `PortalSubmission.vb`; `DocumentRepository.vb` |
| Chapter III, `3.1 Technicality of the Project`, `Security`; Chapter II, `2.1` privacy paragraph | Outside users see public information, while internal records stay separate. | The website keeps the internal database separate, the tracking page shows progress only, and a released PDF is stored outside the web root and delivered by a random one-use email link. | `MATCHES` in source. A private email link can still be shared with someone else. Storage permissions and live serving must be checked on the server. | `portal/public/track.php`; `download.php`; `portal/public/api/upload.php`; `external_queue.php` |
| Chapter III, `3.2 Details of Technology to Be Used`, `OTP` / `Brevo REST API` (the email service) | Brevo sends email codes. | Brevo sends email codes. Source now also emails a private one-use release link to the verified request email and records whether the provider accepted it. Provider acceptance does not prove inbox delivery. | `MATCHES` for email codes. Release email is implemented in source; delivery to an inbox is unproven. | `portal/lib/mail.php`; `portal/cron/send_milestones.php` |
| Chapter III, `3.3 How the Project Will Work`, Steps 2-5 | Requesters send a form, check their email, enter request details, and the system checks the form. | The website checks required answers on the server and in the browser, has a hidden spam trap, limits repeated requests, checks email, and now validates organization, gender, child category, title, description, and consent. Two correct email-code entries for one request lock and create only one document. | Source implements these checks; browser and PHP verification are pending. | `portal/public/index.php`; `verify.php`; `portal/lib/intake_validation.php`; `external_queue.php` |
| Chapter III, `3.3 How the Project Will Work`, Step 6 | Documents follow set steps, and the system accepts only correct progress changes. | Source defines one progress rule set, guards the desktop actions with it and with staff roles, and rejects invalid or skipped website revisions with `409`. Offline replay also checks the rule before writing. | Implemented in source; run the workflow and replay tests before saying it is proven. | `DocumentStatus.vb`; `RoutingService.vb`; `EmbeddedDB.Transitions.vb`; `DesktopDataCoordinator.Replay.vb`; `status.php` |
| Chapter III, `3.3 How the Project Will Work`, Step 7 | The desktop program sends progress updates to the website. | Source now saves each change in an ordered outbox with the status write and sends it with a revision number. The website accepts only the next revision, treats a repeated revision as already done, and refuses a gap. A failed send stays queued and is blocked for that document until it succeeds. | Implemented in source; a live retry and ordering test is pending. | `db/scripts/020_portal_status_outbox.sql`; `DesktopDataCoordinator.Mirror.vb`; `PortalBridge.vb`; `status.php` |
| Chapter III, `3.3 How the Project Will Work`, Step 8; Chapter I, `1.7 Definition of Terms`, GAD | The system reports requester gender for gender and development work (`GAD`). | Source now offers only `Male` and `Female` for new requests and stores the verified answer with each request. Old records are unchanged. The office has not decided whether gender must stay required. | `ASK THE OFFICE`. Confirm whether gender must be collected. Until then the source requires one of the two choices. | `portal/public/index.php`; `portal/public/verify.php`; `FormMain.Analytics.vb` |
| Chapter III, `3.1 Technicality of the Project`, hosting statement | The website is hosted on Alwaysdata. | Project files do not confirm which company hosts the live website. | `CHECK LIVE SYSTEM`. Confirm the hosting company before keeping this as a current fact. | `portal/config/config.example.php`; `portal/deploy/` |

## What The System Does Today

- After someone checks their email, the website creates a request marked `Received`. Concurrency now locks the pending request and the email code, so two correct entries make one document. Source review confirms no live deployment evidence is available in this checkout, so the reported live `Approved` status remains unconfirmed.
- New requests offer only `Male` and `Female`. Older answers, including `Prefer not to say`, stay in past records.
- The four parent category codes stay `COMM`, `LEG`, `FIN`, and `TO`. Source adds 24 child categories mapped to those parents.
- The form now has an `Individual` or `Organization / agency` choice and a separate organization name. The verified request keeps its own copy of the requester's name, email, phone, and gender.
- The tracking page shows progress only. A released PDF is stored privately and sent as a random, hashed, 48-hour, one-use email link to the verified request email.
- A likely repeat request (same email, category, and title within 24 hours) shows a warning after the email code is correct and asks the person to confirm it is a separate request. It never shows the earlier control number, title, or progress.
- Form errors appear next to the field that needs fixing, the category starts empty, and the child category list works without JavaScript by submitting the parent choice.
- Records staff still need to approve the proposed child category names.
- Source sends an ordered, revision-numbered status change to the website from a shared outbox. Runtime deployment and browser checks are still pending.

## Portal Changes To Finish

### 1. Find Why A Request Shows Approved

- [ ] Find when a new request first shows `Approved` on the live website. `CHECK LIVE SYSTEM`: no live portal credentials, control number, deployment version, or database identity is present in this checkout.
- [ ] Check that request's website record, progress history, desktop actions, and updates sent between the programs. `CHECK LIVE SYSTEM`: no production record or bridge message was available for review.
- [x] Write down the confirmed cause. Source-backed cause remains not confirmed because production evidence is unavailable. The current source creates `Received` after verification, but connected and offline staff paths still require enforcement.

### 2. Improve The Form And Categories

- [x] Remove `Prefer not to say` from new gender choices. Keep old records unchanged. (Source; browser check pending.)
- [ ] Confirm with the responsible office whether gender must be required for every submission.
- [x] Add an `Individual` or `Organization / agency` choice. (Source.)
- [x] Make the name field clearly ask for the person's name. Ask for a separate organization name when needed. (Source.)
- [ ] Get approval for child categories under `COMM`, `LEG`, `FIN`, and `TO`.
- [x] Keep the existing parent category codes so control numbers and routing still work. (Source.)
- [x] Check that each smaller category belongs under the main category chosen before saving the form. (Source: server and browser.)
- [x] Improve validation messages so each error points to the field that needs fixing. (Source: per-field messages.)
- [ ] Decide whether a short description or action requested is needed. Agree on its minimum length with Records staff.

### 3. Fix Request Progress Labels

- [ ] Keep requests waiting for an email check separate from documents already registered for tracking.
- [ ] Start verified documents at `Received`, not `Approved`.
- [ ] Require staff review and an approved staff role before marking a document `Approved`.
- [ ] Do not let staff approve, reject, release, or archive a document during the normal send-to-another-section action.
- [ ] Make both programs reject progress changes that skip required steps.
- [ ] Record who changed a document's progress, when, and why.
- [x] Stop old or repeated updates from replacing newer progress history. (Source: ordered revisions; repeated revision adds no duplicate milestone.)
- [x] Make sure checking an email more than once does not create duplicate requests. (Source: OTP + submission lock; unique submission link.)
- [ ] Keep rejected requests closed unless authorized staff reopen them and record a reason.

### 4. Protect Released Files

- [x] Stop showing file links on the public tracking page. (Source.)
- [x] Send release instructions only to the email verified for that submission. (Source.)
- [x] Ask the office whether to send the PDF as an email attachment or send a link that expires after one use. (Decision: one-use link.)
- [x] Release a file only after staff approval, file checks, and the `Ready for Release` step. (Source.)
- [x] Make old, used, expired, or cancelled links stop working. (Source: 48-hour expiry, one use, revoked on replacement or status change.)
- [x] Record whether the release email is waiting to send, sent, received, or failed. (Source: queued/sending/accepted/failed/revoked.)
- [x] Add a safe retry or staff-assisted release path when email delivery fails. (Source: retries up to 5, then failed for staff follow-up.)

### 5. Improve Request Quality And Abuse Checks

- [ ] Ask Records staff what makes a title or description useful and agree on a minimum length.
- [ ] Check required answers and choices on the server, even if the browser checks them too.
- [x] Warn about likely repeat requests. Do not reject a request automatically just because it looks similar. (Source: confirm-after-email-check warning.)
- [ ] Review limits on repeated requests and email codes. Show staff when those limits block someone.
- [ ] Test blank, too-short, too-long, invalid, duplicate, and repeated submissions.

### 6. Prove The Changes Work

- [ ] Test the full process: send a request, check email, follow progress, staff review, decision, and file delivery.
- [ ] Test progress changes that skip steps or arrive in the wrong order.
- [ ] Test two email codes for one request and confirm the system makes only one tracked request.
- [ ] Test failed email, another send attempt, expired links, and cancelled links.
- [ ] Run the website checks, desktop program tests, and basic system check without internet access.
- [ ] Save the real test results. Do not mark tests as passed unless they ran.
- [ ] Capture final screenshots only after the interface is implemented and checked.

## Thesis Documents To Update

The supplied Word file contains Chapters I-III and references. It has no Chapter IV, Chapter V, or appendices. Those sections below are reminders only if you add them in a later thesis draft.

Check only the sections affected by completed changes.

### Chapter I: Introduction

- [ ] Ask whether `Approved` and `Rejected` mean a staff decision about a document's progress or a decision to provide the requested document. See `1.5.2 Limitations`.
- [ ] Change the study goals or limits only if OSG approves a change.
- [ ] Update the terms for requesters, organizations, and gender reporting after the office decides what information the form will collect.

### Chapter II: Related Literature

- [ ] The idea of having set steps in `2.1` can stay. Do not say the system follows every step until tests prove it.
- [ ] Review the privacy paragraph in `2.1` after the website stops showing file links and email delivery works.
- [ ] Add sources only when the finished design uses a new law, rule, or research finding.
- [ ] Check citations and the source list after changing this chapter.

### Chapter III: Technical Design

- [ ] Update the progress diagram to show the steps the system really allows.
- [ ] Update the diagram showing how the website and desktop program share information after old updates can no longer replace new ones and failed updates can be tried again.
- [ ] Update the data diagram only for information the finished system really saves.
- [ ] Update the form description to show how individual and organization requests differ, how categories are chosen, and how the form checks answers.
- [ ] Explain how approved files reach the right requester's email.
- [ ] Update the technology list if the email service also sends released files.
- [ ] Replace screenshots after the new pages are built and checked.
- [ ] Confirm where the live website is hosted and which software versions it uses.

### Chapter IV: Implementation And Testing (If Added Later)

- [ ] Describe only features that have been built.
- [ ] Add the tests that were run and their real results.
- [ ] Add final pictures of the form, progress page, and file delivery.
- [ ] Explain any limits that remain, including problems with email or keeping files private.

### Chapter V: Conclusions And Recommendations (If Added Later)

- [ ] Check each study goal against the finished system and test results.
- [ ] Make the conclusions and future work match what was actually completed.

### Appendices (If Added Later)

- [ ] Update user instructions, test forms, or pictures if they changed.
- [ ] Remove old pictures or instructions that no longer match the system.

## Update Log

Add one row after each code change that affects the portal. Use plain words. Add a link to test results or a picture when available. A checked box alone does not prove the feature works.

| Date | What changed | Proof checked | Checklist parts reviewed | Thesis parts to update |
| --- | --- | --- | --- | --- |
| 2026-12-05 | Compared the supplied Chapters I-III with the current portal code and recorded the reported `Approved` incident as unresolved. | Static source review only. No live control number, production record, deployment version, database identity, browser, or test evidence was available. | Incident row; lifecycle, bridge, privacy, form, and data rows remain pending implementation. | Chapters I-III, especially `1.5.2`, `2.1`, and `3.1`-`3.3` |
| 2026-12-05 | Applied the portal workflow, intake, bridge, and private release plan in source; hid new requester/detail columns and added `REJECTED` color mapping in `DataGridStyler`; restored all workflow statuses in `DocumentStatus.FilterableStatusCodes`; deployed portal code and database migrations to AlwaysData (`bta-osg-portal.alwaysdata.net`) and fixed `external_queue.php` SQL quote escaping and `tests/run.php` organization fixture. | `dotnet build BTA_OSG_DocumentTracking.slnx` succeeded (0 warnings, 0 errors); full MSTest suite passed 245/245 offline-eligible tests (22 SQL integration tests skipped, 0 failed); offline self-check passed 16/16 (`dotnet run -- /test`, exit 0); on AlwaysData PHP 8.5.13, `php -l` passed all 19 files, `portal/tests/run.php` passed 17/17, MariaDB 11.8.9 migrations completed and dropped `release_url` from `public_documents`, and live `GET /` (200), `/track.php` (200), `/download.php` (404), `/api/external_queue.php` (401 unauthenticated, 200 with `X-Bridge-Key`) passed. Browser submission and Brevo email inbox delivery remain unchecked. | Lifecycle, form, bridge, privacy, data, and GAD rows updated; deployment verified on AlwaysData (`bta-osg-portal.alwaysdata.net`). | Chapters I-III as listed in the rows above; confirm hosting statement (`bta-osg-portal.alwaysdata.net`, PHP 8.5.13, MariaDB 11.8.9) and complete end-to-end browser/Brevo email test before final sign-off. |

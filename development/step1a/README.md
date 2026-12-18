# Step 1A discovery laboratory — NOT a release

Baseline: v4.0.6, exact application source retained on main.

Scope: Find every physical signature occurrence throughout an email or chain and present a one-at-a-time checkbox selection. Text, image-only, hyperlinked image, and hybrid signatures must be supported. Preliminary OCR may establish that an image is a signature. Do not assign contact fields, perform detailed OCR, reconcile Notes, query contacts, create contacts, or otherwise change Steps 1B–3.

Discovery must not depend on the current sender's identity or fixed names, occupations, or company dictionaries. A compact signature with limited data can be complete. Preserve layout and physical occurrence identifiers, including separate occurrences that reuse the same graphic. Identify the user's own signatures without dropping third-party signatures in the user's messages.

Acceptance gate: compare every accessible historical email to manually verified expected signature occurrences, including owner, order, image membership, and independent referrals. Do not declare a pass from counts alone. Require no missing or spurious signature choices, preserve the selection UX, and verify on Classic Outlook and Outlook on the web. Unavailable original files and incomplete expected-result inventories remain blockers.

Current prototype: development/step1a/discovery.js is an isolated structural candidate finder. It accepts body text and preliminary OCR observations indexed by physical image position. It is not loaded by the add-in. The synthetic tests cover limited independent discovery behaviors; run with node development/step1a/discovery.test.cjs.

Known incomplete work: acquire inline image occurrences from actual HTML/Office attachments, perform preliminary OCR across those occurrences, handle linked and unreadable images, establish hybrid grouping and representation deduplication, distinguish adjacent referrals and short correspondence from signature boundaries, verify selection in Outlook, and complete actual-file regression cases. The current text heuristic can miss labels or include non-signature content. No raw private email fixtures or real contact information should be committed to the public repository.

Do not replace the production extraction path with this prototype. An explicitly labeled read-only preview may be published solely for user acceptance testing. Do not start Step 1B until Step 1A acceptance is established.


## Discovery-only lab checkpoint

- Independent HTML image inventory is now implemented in image-inventory.js. It records each occurrence and its enclosing link, matches inline attachment identity conservatively, accepts an injected preliminary recognizer, reuses observations for repeated images without merging occurrences, and associates same-row logo evidence with text candidates. It does not perform detailed parsing.
- Text boundary improvements separate repeated complete signature blocks, preserve short signature captions, and improve labels for wrapped names. These are structural heuristics, not an exhaustive classification system.
- Eleven synthetic core tests and eight synthetic browser checks passed. Browser checks exercise linked/repeated images, ambiguous attachment matching, own-image exclusion, hybrid grouping, and single-checkbox selection.
- Actual private regression work: nineteen original messages were decoded in the working environment. Nine targeted actual-text assertions passed, and one actual EML was tested through its original HTML, separately obtained local Tesseract transcriptions of original images, and browser checkbox rendering. Raw message content and contact details are not in this public repository.
- Full acceptance is not established. Some original files are not readable in the current working environment, most available MSGs have only an extracted plain-text body so far, and unresolved false positives, adjacent referrals, incomplete hybrid grouping, missing image references and Outlook-native image retrieval remain. No all-fixtures pass or live Outlook compatibility claim is made.
- To run synthetic tests: node development/step1a/discovery.test.cjs; serve the lab directory locally and open browser-tests.html. The browser test can also be run in a Chromium test harness by loading both scripts and the test HTML into a blank page.
- At this checkpoint neither app.js nor index.html nor the live v4.0.6 manifest was changed. Do not advance to Step 1B yet.


## December 18 read-only Outlook preview

The pane includes an opt-in "Test Step 1A — discovery only" button. It reads the current message, obtains preliminary OCR in the client, lists discovered physical signature occurrences with single selection, and returns to the unchanged v4.0.6 workflow. It cannot parse contact fields, compare contacts or save contacts. app.js and manifest remain unchanged; index.html adds only the three preview script references.

Fourteen synthetic discovery tests passed. In the 19 available original email bodies, the adjacent referral correction separates two referred individuals and the payment-address/form-URL corrections remove two spurious candidates. Other candidate outputs were unchanged in this comparison. The original EML passed a browser integration test with actual message HTML, original image bytes, recorded local OCR transcriptions, and simulated Office.js/Tesseract callbacks. This is not live Outlook or live browser OCR verification. Eight of the 27 original file records were not available as local raw bytes, including the original Ward fixtures. Some historical candidate boundaries/labels still require review; HTML and plain-text representation reconciliation is not complete. The preview uses HTML preferentially and falls back to plain text. Unreadable image candidates are marked tentative, not confirmed contacts. This is a limited user-acceptance preview, not a completed Step 1A release.

## December 18 — user-accepted discovery checkpoint

The user tested the deployed read-only Step 1A preview on two real email chains and explicitly approved preserving the discovery changes. The first test found both the independent image-only contact referral and the sender's signature. The second found both contacts in a chain containing two signature graphics, one of which is hyperlinked. The user reported that the displayed preliminary OCR text was imperfect but the two identities were distinguishable, and accepted that detailed OCR belongs to Step 1B.

This is a successful live user-reported test of those four signature candidates, not independent observation of the Outlook runtime or a pass of every historical fixture. The exact tested code is preserved in branch step1a-accepted-20261218 at merge commit 958cdcd0bfc21fed707653df8f471e150a079dea. Discovery blob: 0da65cd0714f877d23094b4bd908f109ffa40569; image inventory: 99e1391c4a30c256c0818a1fc0e31a2df8d109b1; preview: c8ba3a089b757518a4b815cfe2f1c4115c883972.

Use this checkpoint as the accepted development baseline. Keep the existing v4.0.6 production contact workflow and optional read-only preview available. Do not replace the normal path with a selection-only screen: the selected occurrence must be handed off to Step 1B, which must retain the full original block and associated images and perform detailed OCR only as needed after selection. Step 1B is not implemented or started by this checkpoint. The outstanding broader historical regressions, mixed-image grouping, and verification in both Outlook hosts remain release acceptance obligations. No personal contact names or raw email fixtures are recorded in this public repository.

## v4.1.0 — normal workflow integration

At the user's request, the accepted Step 1A scan replaces the old normal discovery path. The temporary test button and preview panel are no longer mounted. The exact accepted discovery.js and image-inventory.js are unchanged. The Outlook adapter exposes discoverItem to the normal scan, retains the source occurrence information and associated graphics, and no longer mounts its own selection UI. The existing checkbox selection, Use Selected Signature, review and contact write workflow remain in app.js. The existing field parser is invoked only after selection.

Interim image handoff: Step 1B has not been implemented. The selected image-only occurrence uses its preliminary OCR; a selected hybrid combines only its associated preliminary OCR lines with the visible text, eliminating exact repeated lines. This is not a guarantee of complete capture or precise layout order. The review form warns the user to verify image-derived fields and Notes against the original. An unreadable possible image is not allowed to produce an empty contact. The parser is not supplied with the current sender identity as a substitute for the selected image's identity.

Testing: the fourteen core regression tests passed again using the unchanged discovery code. Twelve integration checks executed against the exact new app.js with mocked Office discovery, DOM and contact reads; these exercised normal scan, individual selection, review handoff, no preselection field parsing or contact reads, stale message guard, preliminary OCR warning and no temporary UI. Seven additional source-level adapter assertions covered handoff, hybrid merging, and the unreadable image guard. No live Outlook or Graph write was tested for this integration. The earlier live preview passed the two user-reported image-chain tests. Full historical and both-host release acceptance remain outstanding.

The manifest is deliberately unchanged so no reinstall is required. The pane identifies v4.1.0, while an already installed Outlook ribbon may still display v4.0.6. The user-accepted preview is recoverable from step1a-accepted-20261218. Do not treat this integration as completion of Step 1B.

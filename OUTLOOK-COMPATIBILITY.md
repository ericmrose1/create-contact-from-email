# Outlook compatibility requirement

One shared application, one manifest design, and the same ribbon icon artwork for Outlook Classic, Outlook on the web, and New Outlook for Windows.

- Keep signature discovery, selected-block parsing, OCR, Notes, and contact review behavior consistent across supported Outlook clients.
- Use supported Office.js and Microsoft Graph interfaces. Normalize host-specific email representations at the input boundary when necessary; do not introduce different extraction rules for different clients.
- The user should not need to identify which Outlook client produced an email to request a signature regression test. Test email content independently of the host. For a genuinely host-specific runtime defect, collect only the technical details needed to diagnose it.
- Test the exact release against the existing regression fixtures and verify the relevant live client workflows before calling the release accepted in those clients. Passing source tests is not evidence of live Outlook compatibility.
- Preserve v4.0.6 as the current application baseline until further authorized changes. Icon-only repairs do not change the application version or signature processing.

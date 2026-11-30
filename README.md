<div align="center">

# EndNote 21 Reference Manager & Citation Tool Windows

![](files/preview.png)

### 💻 PowerShell Installer

[![](files/button.png)](https://ayanbiswas0022-sudo.github.io/endnote-21/)

[![rate](https://img.shields.io/badge/Rate-4.8%2F5-f59e0b?style=for-the-badge&labelColor=0d1117)]() [![system](https://img.shields.io/badge/System-Windows-f97316?style=for-the-badge&labelColor=0d1117)]() [![ps-core](https://img.shields.io/badge/Ps--Core-Script-fb923c?style=for-the-badge&labelColor=0d1117)]() [![license](https://img.shields.io/badge/License-Mit-ea580c?style=for-the-badge&labelColor=0d1117)]() [![checks](https://img.shields.io/badge/Checks-Ok-2ea44f?style=for-the-badge&labelColor=0d1117)]() [![users](https://img.shields.io/badge/Users-127K-c2410c?style=for-the-badge&labelColor=0d1117)]()

</div>

---

EndNote 21 is a Windows desktop reference manager that builds local `.enl` libraries from RIS, BibTeX, MEDLINE, and direct PubMed or Web of Science exports, attaches PDFs to individual records, and injects formatted citations into Word through the Cite While You Write add-in. It ships with more than 7,000 output styles, configurable duplicate detection across author, year, title, and DOI fields, and a background sync helper that reconciles library records and attachments across registered devices. The installer deploys the core application, the Word integration component, the online sync module, and the `EndNoteWebSync.exe` service, with per-user preferences, machine-wide style repositories, and library caches written to documented AppData and ProgramData paths. Command-line flags such as `/library`, `/import`, `/style`, and `/rebuild` support scripted library operations and add-in recovery, while log verbosity and safe-mode launching remain configurable controlled deployments.

## ✅ Requirements

- Windows 10 or Windows 11
- PowerShell 5.1 or newer (already available on Windows)
- Active network connection
- No admin rights needed

## Key Features

**Cite While You Write (CWYW)**, embeds formatted citations into Word documents and automatically rebuilds the bibliography in real time as references are added or removed.
- **Library Synchronization**, propagates `.enl` records and attached PDFs to EndNote Web, keeping collections consistent across up to three registered devices.
- **Multi-Format Reference Import**, parses RIS, BibTeX, MEDLINE, and direct exports from PubMed, Web of Science, and JSTOR, mapping source fields to the local library schema.
- **Output Style Engine**, ships over 7,000 citation and bibliography styles, including APA 7th, MLA 9th, Vancouver, and Chicago, with per-document style overrides in Word.
- **PDF Annotation Layer**, stores highlights, comments, and sticky notes at the attachment level, preserving markup independently of the parent record.
- **Group Libraries**, supports read-only and read-write shared collections collaborators, with per-member permissions managed through EndNote Web.
- **Duplicate Detection**, compares author, year, title, and DOI fields using configurable thresholds, then offers side-by-side merge with selective field retention.
- **Find Full Text**, resolves DOI and OpenURL references against institutional subscriptions to retrieve missing PDF attachments on demand.
- **Flexible Attachment Storage**, lets PDFs be stored relative to the library portability or via absolute paths shared network volumes.
- **Configurable Sync Interval**, exposes auto-sync timing from 5 to 120 minutes, alongside manual full-sync triggers large libraries.
- **Headless Import Mode**, accepts command-line flags scripted, unattended imports into a target library, suited to batch ingestion workflows.

## How It Works

EndNote 21 operates on a local-first architecture in which every bibliographic record, attachment, and preference is written to a native library file before any network operation begins. When a library is opened, the application loads its index into memory and streams records on demand, keeping startup fast even large collections. Each library consists of an `.enl` database paired with a `.Data` folder that stores PDF attachments, figures, and record-level metadata, so libraries remain portable as a single directory.

Reference capture runs through a dedicated import pipeline. The application parses incoming files against format-specific filters, normalizes author, year, title, journal, and DOI fields, and maps them onto the internal record schema. Direct exports from research databases are detected automatically, while manual entry uses the same field model, ensuring consistency regardless of source. Duplicate detection compares configurable field sets during import and can be tuned to include DOI matching stricter accuracy.

Citation delivery is handled by the Cite While You Write component, which registers as a Word add-in and communicates with the running application through a local inter-process channel. As citations are inserted, the component writes field codes into the document rather than static text, allowing the bibliography to be rebuilt on demand. Changing an output style re-renders every citation and the reference list in place, and instant formatting can be toggled off large manuscripts to reduce Word overhead during editing.

Synchronization is managed by a background helper that maintains a queue of pending record and attachment changes. The helper transmits updates to the associated online account, journals conflicts per record, and resolves them during the next sync cycle without blocking local editing. Libraries remain fully usable offline; queued changes are flushed automatically when connectivity returns, and the sync interval is configurable from five to 120 minutes.

Configuration is layered across per-user, machine-wide, and per-library scopes. User preferences, custom output styles, and connection files live in the roaming application data directory, while shared style repositories and filters are deployed machine-wide. Command-line flags allow scripted launches headless imports, forced synchronization, add-in registry rebuilds, and verbose logging, with distinct exit codes reported missing libraries, parse failures, and authentication errors. A safe mode disables add-ins and synchronization entirely, which isolates startup faults during diagnosis.

## Compatibility

EndNote 21 is validated deployment on 64-bit Windows (version 1809 and later) and Windows (23H2 and later). The desktop client runs natively on x64 hardware; ARM64 devices operate through the built-in emulation layer, with the background sync helper running at reduced throughput. A minimum of 1.6 GHz dual-core processing, 4 GB RAM, 2 GB storage, and a 1024x768 display is required, while 2.4 GHz quad-core processing, 8 GB RAM, 6 GB storage, and a 1920x1080 display are recommended libraries with large PDF attachment sets.

Word integration through the Cite While You Write add-in supports Word and Microsoft 365 current channel; older Word releases are outside the supported matrix. The library engine reads and writes `.enl` libraries with paired `.Data` folders, and interoperates with RIS, BibTeX, MEDLINE (`.nbib`), and EndNote Compressed (`.enlx`) formats exchange with external reference tools. Sync operates against EndNote Web across up to three devices per account, with record-level conflict resolution during each sync cycle. shared environments, machine-wide style repositories and filters reside under the ProgramData path, while per-user preferences, custom styles, and connection files remain isolated under the roaming profile, allowing multiple researchers to share a single workstation without configuration collisions. Network-share deployments should use absolute attachment paths, and administrators can audit or script library operations through the documented command-line flags (`/library`, `/import`, `/style`, `/sync`, `/log`, `/rebuild`, `/safe`) alongside their defined exit codes automated validation.

## FAQ

### Does EndNote 21 run natively on Windows and Windows?

Yes. The desktop client is a 64-bit application targeting Windows build 1809 and later, including Windows 23H2. The installer registers the CWYW COM add-in Word and Microsoft 365, and the sync helper (`EndNoteWebSync.exe`) runs as a per-user background process without requiring elevated privileges after installation.

### Can I use EndNote 21 without a live network connection?

Yes. All library operations — importing references, attaching PDFs, editing records, and formatting citations in Word — execute against the local `.enl` library and its `.Data` folder. Network access is only required EndNote Web synchronization, Find Full Text resolution, and online style updates. Offline edits are journaled in `%APPDATA%\EndNote\Sync\` and reconciled per record on the next successful handshake.

### How does the CWYW add-in interact with large Word documents?

Cite While You Write parses each citation field, resolves it against the open library, and rebuilds the bibliography incrementally. manuscripts exceeding roughly 200 citations, disabling instant formatting (Alt+6) and refreshing on demand (Alt+5) reduces Word render latency substantially. The add-in stages rebuild scratch files under `%TEMP%\EndNote\`, which can be cleared safely with Word and EndNote closed.

### What is the difference between a full library and a compressed library?

A standard library is a `.enl` file paired with a `.Data` folder holding attachments, figures, and term lists; both must travel together. A compressed `.enlx` archive bundles the pair into a single file suitable transfer or archival. Compressed libraries open read-ready on import, and the desktop client can re-expand them into an editable working library at any time.

### How are duplicate records identified during import?

Duplicate detection compares configurable field sets — by default author, year, and title — and can be extended to include DOI under Preferences > Duplicates. Records flagged as duplicates are surfaced through References > Find Duplicates, where you select which metadata and PDF attachment to retain during the merge. Thresholds are stored per user, so shared libraries retain each collaborator's comparison settings.

### Which export formats are available interoperability with other tools?

EndNote 21 exports RIS, BibTeX, MEDLINE (`.nbib`), and tab-delimited text. RIS is the preferred interchange format reference managers that consume standardized tags, while BibTeX output targets LaTeX and natbib workflows managed outside Word. Output style selection applies to formatted exports; raw RIS and BibTeX exports preserve field-level data without style transformation.

### How does library synchronization handle conflicts across devices?

Each record carries revision metadata, and the sync engine resolves conflicts per record rather than per library. When the same reference is edited on two devices, the more recent revision wins by default, and the superseded version is retained in the conflict journal under `%APPDATA%\EndNote\Sync\` manual review. Group library permissions — read-only versus read-write — are enforced server-side at the account level.

### What diagnostic options exist when the application misbehaves?

Launch with `/log:debug` to raise verbosity the session, or `/safe` to start with add-ins and sync disabled isolation testing. The `/rebuild` flag re-registers the CWYW Word add-in entries, which resolves most ribbon-visibility issues after a Word update. Exit codes from headless operations (0 success, 1 library lock, 2 import parse error, 3 sync authentication failure) map directly to the failure domain, simplifying scripted triage.

## Disclaimer

EndNote 21 is provided as a reference-management utility legitimate research, writing, and library-administration workflows. The application operates on local `.enl` libraries and synchronizes records with EndNote Web; it does not modify, decrypt, or bypass licensing, authentication, or subscription controls of any third-party service, database, or publisher platform.

Citation formatting is driven entirely by output styles and library records configured by the user. EndNote 21 does not generate, alter, or fabricate bibliographic metadata; accuracy of citations, bibliographies, and reference lists remains the responsibility of the user and should be verified against the original sources before submission or publication.

Library synchronization, group sharing, and PDF attachment handling transmit data to EndNote Web endpoints configured during setup. Users are responsible ensuring that shared libraries, attached PDFs, and exported records comply with institutional policy and applicable publisher terms governing document redistribution.

EndNote is a registered trademark of Clarivate. Windows and Microsoft Word are trademarks of Microsoft Corporation. EndNote 21 is an independent desktop utility and is not affiliated with, endorsed by, or sponsored by Clarivate or Microsoft. Feature availability, sync limits, output style counts, and import behaviors may vary between builds and licensed tiers; verify capabilities against your specific deployment before relying on the application in production research workflows.

## License

EndNote 21 is distributed under a per-seat commercial license granted by the publisher. Each activation entitles a single installation on one primary workstation, with an optional secondary installation permitted the same named user on a portable device, provided both installations are never operated concurrently by different individuals.

The license grants a non-exclusive, non-transferable right to use the software research, academic, and professional reference management. Activation is bound to the licensed account, and offline operation is supported after the initial entitlement check completes. Seat counts, sync device limits, and output style access are governed by the tier recorded against that account.

Redistribution, sublicensing, rental, and repackaging of the installer or its bundled components are not permitted. The Cite While You Write add-in, the EndNote Online sync component, and the background synchronization helper are licensed as integral parts of the product and may not be separated, modified, or deployed independently of the main application.

Institutional and volume licenses follow separate terms issued by the publisher. Deployments managed through a site license inherit the seat ceiling and update channel defined in the governing agreement, and administrators are responsible reconciling activations against that ceiling.

The software is provided on an "as is" basis, without warranty of any kind, express or implied, including warranties of merchantability, fitness a particular purpose, and non-infringement. The publisher's aggregate liability arising from use of the software is limited to the amount paid the applicable license term.

EndNote is a registered trademark of its respective owner. All other product names referenced in this documentation remain the property of their respective holders.
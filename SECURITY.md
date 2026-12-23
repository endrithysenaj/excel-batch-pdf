# Security and responsible use

## Scope

Excel Batch PDF is a local CLI intended for **trusted** workbooks and job configurations. It is not a security sandbox, document sanitizer, antivirus or multi-tenant upload service. Do not expose it directly to untrusted web uploads without separate resource limits, isolation, validation and a dedicated security review.

## Existing safeguards

- No intended in-place source modifications; non-overlapping input/output paths, source hashes, collision checks, and staging before publication.
- Read-only input/config/font mounts, a non-root execution user, and disabled runtime networking in the supplied Compose service.
- An isolated LibreOffice profile with a high macro-security setting; no need to run workbook macros.
- Restricted template fields without expression evaluation, literal text writes instead of formula insertion, and XML parsing with external entity/network resolution disabled for targeted edits.
- Read-only PDF integrity checks. Native mode uses your installed applications and operating system, and does not have the same container isolation.

These safeguards do not eliminate risks from malformed/huge ZIP packages, crafted documents, vulnerable dependencies, external workbook references, renderer bugs, resource exhaustion, or malicious local processes. Keep Python, dependencies, LibreOffice and Docker up to date. Use trusted inputs and separate copies, and consider additional isolation in sensitive environments.

## Private information

Before publishing a repository, review the actual staged files and history. The ignore rules help prevent common accidental commits but are not an anonymization guarantee. Do not publish client workbooks, local configurations, proprietary fonts, logs, manifests, screenshots or PDFs containing real information.

## Reporting

Report a suspected vulnerability through the repository's private vulnerability reporting or security advisory mechanism when available. If it is not enabled, ask the maintainer for a private reporting channel without disclosing exploit details in a public issue. Include the version, environment, impact, and a minimal **fictional** reproduction.

Public functional bugs can use the standard issue tracker. Resolve and disclose security fixes responsibly; the latest maintained release is the recommended version.

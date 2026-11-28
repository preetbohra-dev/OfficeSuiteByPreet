# Security Policy

## Supported versions

Workdeck is a young project. Security fixes are made only for the **latest release**. Please
update to the newest version from the [releases page](https://github.com/preetbohra-dev/OfficeSuiteByPreet/releases)
before reporting, and check whether the problem still happens there.

| Version        | Supported |
| -------------- | --------- |
| Latest release | Yes       |
| Older releases | No        |

## Reporting a vulnerability

**Please do not report security problems in public issues, discussions or pull requests.**

Report privately in one of these ways:

1. **GitHub private vulnerability reporting** (preferred): go to the repository's
   [Security tab](https://github.com/preetbohra-dev/OfficeSuiteByPreet/security) and choose
   **Report a vulnerability**.
2. **Email**: <preetbohra30@gmail.com>, with "Workdeck security" in the subject.

Please include:

- What the problem is and what an attacker could do with it.
- Steps to reproduce, and a proof-of-concept file if one is involved (for example a crafted
  `.docx`, `.xlsx`, `.pptx` or `.pdf`).
- The Workdeck version and your operating system and version.

## What to expect

- We aim to acknowledge your report within **3 working days**.
- We will keep you updated while we investigate and fix it, and agree a disclosure date with you.
- Once a fix is released we will publish a security advisory and credit you, unless you prefer to
  stay anonymous.

## Scope

Things we especially want to hear about:

- Opening a crafted document leading to code execution, file access outside what the user chose,
  or a crash that can be triggered remotely.
- Electron hardening gaps (for example a renderer gaining Node.js access, or unsafe IPC).
- Any network connection Workdeck makes that the user did not turn on (Workdeck is offline by
  default; see [docs/PLAN.md](docs/PLAN.md)).
- Document text being sent to an AI provider without the user's clear consent.
- Problems in the update mechanism.

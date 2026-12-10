# Security Policy

## Supported versions

Security fixes are applied to the current default branch.

## Reporting a vulnerability

Do not publish exploit details, credentials, personal data, or sensitive logs in a public issue. Contact the repository maintainer privately through the GitHub profile and include:

- A concise description of the issue
- Steps to reproduce in a safe test environment
- The affected component or version
- Potential impact

## Credential safety

Never commit API keys, tokens, passwords, private keys, cookies, session values, or production configuration. Use Worker secrets or local ignored environment files.

If a credential is accidentally published, revoke or rotate it immediately. Removing it from the latest commit does not remove it from Git history or existing clones.

## Deployment safety

- Restrict administrator access.
- Use separate development and production resources.
- Validate webhook signatures.
- Apply least-privilege permissions to integrations.
- Keep dependencies and runtime components updated.
- Back up persistent data before schema changes.

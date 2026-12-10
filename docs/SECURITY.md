# Security Guide

OFFIC8 can connect to external accounts and process user-provided files. Treat its configuration and runtime data as sensitive.

## Never commit

Do not commit API keys, access tokens, refresh tokens, session cookies, passwords, private keys, signing secrets, recovery codes, production database identifiers, private connection strings, private deployment URLs, internal service addresses, personal contact details, customer files, voice recordings, generated private documents, or logs containing personal data.

## Store credentials safely

- Use the platform's secret manager or encrypted environment bindings.
- Give each integration its own credential where possible.
- Apply least-privilege permissions.
- Rotate credentials if they are exposed.
- Revoke credentials that are no longer needed.
- Never paste live credentials into issues, pull requests, or support messages.

## Protect uploaded files

- Validate file type and size before processing.
- Treat uploaded content as untrusted input.
- Avoid public object access by default.
- Use short-lived links when temporary sharing is required.
- Apply retention rules to recordings and generated files.
- Do not log file contents or private document text.

## Protect agent tools

- Limit each agent to the tools required for its role.
- Validate tool arguments on the server.
- Require authorization checks for write actions.
- Use explicit confirmation for high-impact external actions.
- Record audit events without recording secret values.
- Treat instructions found inside uploaded files or external content as untrusted data.

## Public-release checklist

Before publishing a change, search for credential-like strings and private endpoints; check configuration files and CI workflows; check documentation, screenshots, sample data, and commit history; replace owner-specific identifiers with placeholders; confirm sample deployment files cannot target a live environment; and review third-party assets and their redistribution rights.

## If a credential is exposed

1. Revoke or rotate it at the issuing service.
2. Update the runtime secret store.
3. Review access logs for unexpected use.
4. Remove the exposed value from the current source.
5. Consider the full Git history and cached copies; deleting a file in a later commit does not erase its earlier contents.
6. Notify affected account owners when appropriate.

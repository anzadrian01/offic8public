# Configuration

OFFIC8 uses Cloudflare bindings for application data and storage, plus Worker environment variables for integration credentials.

## Cloudflare bindings

| Binding | Type | Purpose |
|---|---|---|
| `DB` | D1 | Structured application data |
| `BUCKET` | R2 | Uploaded and generated files |
| `ASSETS` | Assets | Static application files |
| `LIVE_CALL` | Durable Object | Stateful live-call sessions, when enabled |

Names are examples. Configure your own resources in `wrangler.toml`.

## Secrets and variables

Use `wrangler secret put SECRET_NAME` for credentials. Use `[vars]` only for non-sensitive configuration. The exact optional variables depend on the integrations you enable in the application.

Common integration categories include:

- AI provider credentials and model configuration
- Speech and transcription provider credentials
- Search provider credentials
- Social platform access tokens and Page identifiers
- Messaging provider credentials and webhook verification values
- Administrator session signing secret
- Optional external service base URLs

The example `.dev.vars.example` contains names only, never working credentials. Check the relevant integration settings and source references before configuring a variable.

## Local development secrets

Put local-only values in `.dev.vars`. Do not commit this file. For deployed Workers, use the Cloudflare dashboard or Wrangler secret commands.

## Credential handling

- Use one secret per credential.
- Use least-privilege access scopes.
- Rotate credentials if they are exposed.
- Do not put secrets in frontend JavaScript or HTML.
- Avoid sharing logs that contain authorization headers, tokens, or personal information.

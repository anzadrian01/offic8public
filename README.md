# OFFIC8 – AI-Powered Virtual Office

OFFIC8 is an AI-powered virtual office environment that brings a visual workspace, configurable AI agents, conversations, task workflows, knowledge resources, and integrations into one interface.

> This repository is the public, sanitized edition of OFFIC8. It is intended for learning, self-hosting, customization, and community contributions.

## What it includes

- **Virtual office interface** — an interactive office workspace with agent presence and activity.
- **AI agent workspace** — configurable agent profiles, instructions, model assignments, and agent-specific conversations.
- **Team collaboration** — shared conversations, individual agent chats, and task-oriented workflows.
- **Knowledge and skills** — a Learning Center with agent lessons, reusable skills, and reference material.
- **Document workflows** — workbook reading, report generation, and document-oriented utilities.
- **Media and voice experiences** — interfaces and workflows for audio, voice interactions, and visual agent experiences.
- **Integrations** — configurable connections to external services, messaging, storage, and AI providers.
- **Cloud deployment** — a Cloudflare Workers architecture with D1, R2, and optional Durable Objects.
- **Mobile wrapper** — an Android application shell based on Capacitor.

Feature availability depends on configuration and the external services you connect. Some integrations require additional setup and permissions.

## Repository layout

| Path | Purpose |
|---|---|
| `worker.js` | Worker API and application backend |
| `index.html` | Main virtual office application |
| `community-news.js` | Community/news utilities |
| `report-engine.js` | Spreadsheet and report processing |
| `portable.html` | Portable application entry |
| `pair.html` | Device pairing interface |
| `m/` | Mobile web experience and theme assets |
| `app/` | Capacitor Android wrapper and native plugins |
| `assets/` | Application assets and sample conversation data |
| `learning/` | Agent skills, lessons, and learning catalog |
| `docs/` | Setup, configuration, architecture, and operations guides |

## Quick start

1. Review [Installation](docs/INSTALLATION.md).
2. Review [Configuration](docs/CONFIGURATION.md).
3. Copy `.dev.vars.example` to `.dev.vars` for local development and fill in your own values.
4. Copy `wrangler.example.toml` to `wrangler.toml`, then set up your own Cloudflare resources.
5. Install the required Node.js dependencies and run the local development command described in the installation guide.

Do not commit `.dev.vars`, `.env`, credentials, access tokens, or private configuration files.

## Deployment

See [Deployment](docs/DEPLOYMENT.md) for a guided Cloudflare Workers deployment, including D1, R2, Durable Objects, and environment configuration.

## Public edition notes

The application source, Worker backend, main interfaces, Android native source, core map asset, sample chatter data, and selected agent learning resources are included. Large generated voice/video media packs and some optional build artifacts are not mirrored in this initial public edition. They can be added separately after asset ownership, redistribution rights, and repository size are reviewed.

The public configuration files use placeholders. You must configure your own resources and credentials before deployment.

## Security

- Keep all credentials in local environment files or your deployment platform's secret store.
- Never put provider keys or access tokens in browser code, source files, screenshots, or issue reports.
- Use unique administrator credentials and restrict access to administrative features.
- Use separate development and production resources.
- Read [SECURITY.md](SECURITY.md) before reporting a vulnerability.

## Customization

- Agent profiles and instructions can be customized in the application settings.
- Add or adapt skills under `learning/skills/`.
- Add lessons under `learning/lessons/`.
- Configure integrations using the documented environment variables and application settings.

## Contributing

See [CONTRIBUTING.md](CONTRIBUTING.md). Please keep pull requests focused, document configuration changes, and never include secrets or private user data.

## License

No open-source license has been applied yet. Until a license is added, all rights are reserved by the copyright holder. You may view and fork the repository on GitHub, but redistribution and other reuse are not automatically granted.

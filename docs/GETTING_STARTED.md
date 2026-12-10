# Getting Started

This guide introduces the public OFFIC8 edition and the steps for preparing your own instance.

The repository includes the application Worker, web interface, selected assets, agent learning resources, and an Android wrapper. Some large media packs and optional build artifacts are not included. Review the repository README before attempting a full mobile build.

## 1. Prepare an isolated environment

You will need:

- Node.js 20 or newer and npm.
- A Cloudflare account for hosted deployment.
- Git and the Wrangler CLI.
- Your own D1 database and R2 bucket.
- A secure place to store administrator and integration credentials.

Use resources that you own or are explicitly authorized to administer.

## 2. Get the code

Clone the public repository and enter its directory:

```bash
git clone https://github.com/anzadrian01/offic8public.git
cd offic8public
```

## 3. Prepare local configuration

Copy the example configuration files:

```bash
cp wrangler.example.toml wrangler.toml
cp .dev.vars.example .dev.vars
```

On Windows PowerShell:

```powershell
Copy-Item wrangler.example.toml wrangler.toml
Copy-Item .dev.vars.example .dev.vars
```

Edit the local files with your own resource names and credentials. These local files are ignored by Git.

## 4. Create storage resources

Create a D1 database and an R2 bucket in your own account. Update the local bindings in `wrangler.toml` with your resource names and database identifier.

Keep development, preview, and production resources separate. Do not point a test deployment at a live database or bucket.

## 5. Run locally

Install dependencies and start the local Worker:

```bash
npm install
npx wrangler dev
```

Open the local address printed by Wrangler. Complete the administrator setup and configure only the integrations you intend to use.

## 6. Test before deployment

- Confirm administrator authentication works.
- Confirm the D1 and R2 bindings point to your test resources.
- Configure model connections using your own credentials.
- Test each external integration independently.
- Test uploads, generated outputs, and access controls.
- Confirm logs do not expose credentials or private user data.

## 7. Deploy

When local testing is complete, follow [Deployment](DEPLOYMENT.md). Review [Configuration](CONFIGURATION.md) and [Security](SECURITY.md) before exposing your instance publicly.

## Important

This is a community-facing source distribution. Feature availability depends on the enabled modules and external integrations you configure. Review the code and configuration for your own security and operational requirements before using it with real users or sensitive data.

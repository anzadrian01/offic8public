# Installation

## Requirements

- Node.js 20 or newer
- npm or another compatible package manager
- A Cloudflare account for hosted deployment
- Wrangler CLI (installed through `npx` in the examples below)
- Git

## 1. Get the code

```bash
git clone https://github.com/anzadrian01/offic8public.git
cd offic8public
```

## 2. Prepare local configuration

Copy the example files:

```bash
cp wrangler.example.toml wrangler.toml
cp .dev.vars.example .dev.vars
```

On Windows PowerShell:

```powershell
Copy-Item wrangler.example.toml wrangler.toml
Copy-Item .dev.vars.example .dev.vars
```

Edit the local files with your own resource names and credentials. These files are ignored by Git.

## 3. Create Cloudflare resources

Create a D1 database and an R2 bucket. Update the bindings in your local `wrangler.toml` with the identifiers and names returned by Cloudflare. If using Durable Objects, follow the migration settings in the configuration example and verify the class implementation in `worker.js`.

## 4. Install and run

```bash
npm install
npx wrangler dev
```

Open the local URL printed by Wrangler.

## 5. First run

- Open the application.
- Complete the administrator setup if prompted.
- Configure at least one AI provider through the application settings or Worker secrets.
- Test each integration before enabling it for normal use.
- Keep a separate test database and storage bucket for development.

## Android wrapper

The Capacitor wrapper is under `app/`. See [app/README.md](../app/README.md). Android builds require Android Studio and the Android SDK.

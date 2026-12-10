# Deployment

## Before deploying

1. Review [Configuration](CONFIGURATION.md).
2. Create your own D1 database and R2 bucket.
3. Update your local `wrangler.toml` from `wrangler.example.toml`.
4. Add required credentials as Worker secrets.
5. Confirm that your production and development resources are separate.

## Deploy with Wrangler

```bash
npx wrangler login
npx wrangler deploy
```

## Add a secret

```bash
npx wrangler secret put SECRET_NAME
```

Enter the value when prompted. Never put the value directly in a command that may be saved in shell history.

## D1

Apply the project's database schema or migrations using the migration files included in the repository. If no migration folder is present in your checkout, inspect the Worker initialization logic and create a backup before changing a live database.

## R2

Create the bucket before deployment and ensure the binding name matches the Worker code. Configure CORS only for the origins that need direct browser access.

## Continuous deployment

A deployment workflow can be added to GitHub Actions using repository secrets for the deployment token and account configuration. Do not copy a personal deployment workflow or account-specific identifiers into a public repository.

## Rollback

Keep a known-good deployment and database backup before applying schema changes. Worker code rollback does not automatically reverse database writes or schema migrations.

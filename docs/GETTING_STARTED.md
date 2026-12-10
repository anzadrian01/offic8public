# Getting Started

This guide describes the general setup sequence for an independent OFFIC8 instance.

> The public repository is currently in its documentation-first release stage. The application source and a verified deployment manifest are not included in this initial commit. Do not deploy this repository as an application yet.

## 1. Prepare an isolated environment

Create a dedicated project for your OFFIC8 instance. Keep development, test, and production resources separate.

Prepare:

- A source-control repository for your deployment.
- A runtime environment capable of running the OFFIC8 Worker application.
- A database binding for application state.
- An object-storage binding for uploaded files and generated outputs.
- A secure place to store credentials and session secrets.

Use resources that you own or are explicitly authorized to administer.

## 2. Plan your storage

The application architecture uses two distinct storage roles:

| Storage role | Typical use |
| --- | --- |
| Relational database | Agent settings, task metadata, configuration, and application records |
| Object storage | Uploaded references, generated files, and other binary assets |

Create separate development and production resources. Do not reuse a live database or storage bucket for experiments.

## 3. Configure secrets

Store credentials in your runtime's secret manager or encrypted environment bindings. Do not put them in source files, examples, screenshots, commit messages, or issue reports.

Use unique values for administrative session signing, model-provider authentication, external integration authentication, and webhook verification.

See [Configuration](CONFIGURATION.md) for a generic variable checklist.

## 4. Configure integrations

Enable only the integrations you intend to use. For each one:

1. Create or select an account that you control.
2. Create credentials with the minimum required permissions.
3. Add credentials to the runtime secret store.
4. Configure non-secret identifiers separately.
5. Test read-only access first.
6. Enable write or publishing actions only after verifying the target account and permissions.

## 5. Validate before launch

Before making an instance public:

- Confirm that no development resources are bound to production.
- Confirm that admin authentication is enabled.
- Confirm that uploaded files are access-controlled as intended.
- Confirm that logs do not expose credentials or private user data.
- Test agent-to-agent delegation and task failure handling.
- Test each integration independently.
- Review public routes, CORS rules, and rate limits.

## 6. Keep your deployment maintainable

Document your own resource names and operational procedures privately. Keep private deployment notes out of the public repository.

When updating the application, test changes in an isolated environment before promoting them to production.

# @elisra-devops/docgen-data-provider

[![npm](https://img.shields.io/npm/v/@elisra-devops/docgen-data-provider)](https://www.npmjs.com/package/@elisra-devops/docgen-data-provider)
[![license: MIT](https://img.shields.io/badge/license-MIT-yellow.svg)](./LICENSE)

TypeScript library that reads (and, for a few actions, writes) Azure DevOps data for DocGen through the REST APIs: work items and queries, Git, pipelines and releases, tests, and JFrog build links.

```text
Azure DevOps  ->  docgen-data-provider  ->  docgen-content-control  ->  docgen-skins  ->  docgen-json-to-word
```

The DocGen system overview is in `docgen-api-gate` under `docs/system-overview.md`.

## Usage

```ts
import DgDataProviderAzureDevOps from '@elisra-devops/docgen-data-provider';

const provider = new DgDataProviderAzureDevOps(orgUrl, token, apiVersion, jfrogToken); // last two optional
const tickets = await provider.getTicketsDataProvider();
const workItem = await tickets.GetWorkItem('<project>', '123');
```

- `orgUrl`: the collection or organization URL, **with a trailing slash**.
- `token`: a PAT as it is, or `bearer:<access-token>`.

## Modules

| Factory | Covers | Main calls |
|---|---|---|
| `getMangementDataProvider()` | projects, profile, identity, access checks | `GetProjects`, `GetProjectByName`, `CheckOrgUrlValidity`, `ProbeProjectAccess` |
| `getTicketsDataProvider()` | work items, WIQL and shared queries, historical queries, attachments | `GetWorkItem`, `GetSharedQueries`, `GetQueryResultsFromWiql`, `CompareHistoricalQueryResults`, `CreateNewWorkItem`, `UpdateWorkItem` |
| `getGitDataProvider()` | repositories, branches, tags, commits, pull requests and their linked items | `GetCommitsInCommitRange`, `GetItemsInCommitRange`, `GetFileFromGitRepo` |
| `getPipelinesDataProvider()` | builds, releases, previous successful run, artifacts | `GetPipelineRunHistory`, `findPreviousSuccessfulBuild`, `GetReleaseByReleaseId`, `TriggerBuildById` |
| `getTestDataProvider()` | test plans, suites, cases, points, runs, steps | `GetTestPlans`, `GetTestSuitesByPlan`, `GetTestCasesBySuites`, `CreateTestRun` |
| `getResultDataProvider()` | test result summaries, test reporter, MEWP coverage and validation reports | `getCombinedResultsSummary`, `getTestReporterResults` |
| `getJfrogDataProvider()` | JFrog build URLs (needs `jfrogToken`) | `getCiDataFromJfrog` |

`GetSharedQueries` expects a query folder layout per document type and falls back to the given root folder when the dedicated folder is missing.

## Settings (environment variables, all optional)

| Variable | Purpose |
|---|---|
| `DOCGEN_FETCH_CONCURRENCY` | parallel Azure DevOps reads in one prefetch (default 4) |
| `LOG_LEVEL`, `LOG_FORMAT`, `DIAGNOSTICS_CAPTURE_ENABLED` | logging |
| `MINIOSERVER`, `MEWP_EXTERNAL_INGESTION_BUCKET`, `MEWP_EXTERNAL_MAX_FILE_SIZE_BYTES` | external files used by the MEWP reports |

## Layout

`src/modules/` (one data provider per area), `src/helpers/tfs.ts` (HTTP client with retries), `src/utils/`, `src/models/`, `src/tests/`.

## Develop

Node 20 (the version CI uses).

```bash
npm ci
npm run lint
npm test
npm run build      # tsc -> bin/
```

## Release

Today (GitHub Actions):

- Pull requests to `main`: `ci.yml` and `npm-token.yml` (blocks the merge if the publish token is missing or expired).
- Merge to `main` (or a manual run): `release.yml` builds, bumps the version from the commit messages, skips publishing if that version is already on npm, publishes, and reverts the bump if publishing fails.

After the move to Azure DevOps Server the replacing pipeline must keep this behaviour and publish to the JFrog npm repository.

**Release order:** publish before `docgen-content-control`, then raise the dependency version there.

## Rules and cautions

- The HTTP client in `src/helpers/tfs.ts` sets `rejectUnauthorized: false`, so server certificates are **not verified**. Changing that needs the server's CA to be trusted where this runs.
- Saved legacy keys (for example `linkedMomQueries`) stay accepted by `GetSharedQueries`.
- New reads against large projects must stay bounded (batch and limit concurrency).

## Publishing to JFrog

This is a library: it is published, not deployed. `docgen-content-control` installs it while its image is built.

| JFrog npm repository | Purpose |
|---|---|
| local | holds the `@elisra-devops` packages (publish here) |
| remote | proxies the public npm registry |
| virtual | combines both (install from here) |

The pipeline, on merge to `main`:

1. Raise the version (a published version can't be overwritten).
2. Install, test, build and publish, with the credentials coming from the pipeline's secret store:

```bash
npm ci
npm test
npm run build
npm publish --registry https://<jfrog>/artifactory/api/npm/<npm-local>/
```

3. In `docgen-content-control`, install the new version, commit `package.json` and `package-lock.json`, build and push its image, and update the image tag in the deployment. The change reaches production only after this step.

## License

MIT, see [LICENSE](LICENSE).

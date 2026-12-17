---
title: FastAPI
description: A FastAPI server
tags:
  - fastapi
  - hypercorn
  - python
---

# FastAPI Example

This example starts up a [FastAPI](https://fastapi.tiangolo.com/) server.

[![Deploy on Railway](https://railway.app/button.svg)](https://railway.app/template/-NvLj4?referralCode=CRJ8FE)
## ✨ Features

- FastAPI
- [Uvicorn](https://www.uvicorn.org/)
- Python 3

## 💁‍♀️ How to use

- Clone locally and install packages with pip using `pip install -r requirements.txt`
- Run locally using `uvicorn main:app --reload`

## 📝 Notes

- To learn about how to use FastAPI with most of its features, you can visit the [FastAPI Documentation](https://fastapi.tiangolo.com/tutorial/)
- To learn about Hypercorn and how to configure it, read their [Documentation](https://hypercorn.readthedocs.io/)

## ☁️ AWS deployment (Lambda + S3)

The app runs on AWS Lambda behind a Lambda Function URL (HTTPS, no servers to
manage); generated workbooks are stored in a private S3 bucket and deleted
after 7 days. At low traffic this costs effectively nothing.

How it fits together: `Dockerfile` builds a normal FastAPI container that also
includes the [AWS Lambda Web Adapter](https://github.com/awslabs/aws-lambda-web-adapter),
and `template.yaml` (AWS SAM) creates the function, its URL, the bucket and
permissions. The same image still runs anywhere with `docker run`.

### Deploying (no local tools needed)

GitHub Actions builds and deploys on every push to `main`
(`.github/workflows/deploy-aws.yml`). It signs in to AWS with GitHub's OIDC
identity — no AWS keys are stored in GitHub — and can only do so from
workflows running on `main` of this repository.

**1. One-time AWS setup (AWS console, ~5 minutes)**

1. In the AWS console, pick the region you want (top-right), e.g. `us-east-1`.
2. Open **CloudFormation → Create stack → With new resources**.
3. Choose **Upload a template file** and upload **`deploy/aws-bootstrap.yaml`**
   (on GitHub open the `deploy` folder → `aws-bootstrap.yaml` → *Download raw
   file*). Not `template.yaml` at the repo root — that one is deployed by the
   workflow and fails in the console with "'ImageUri' must be set". On the next
   screen the parameters should be `GitHubRepo`, `GitHubBranch`,
   `AppStackName` and `CreateOidcProvider`.
4. Stack name: **`github-deploy-setup`** (the workflow looks for this name).
5. Parameters: keep the defaults. If **IAM → Identity providers** already lists
   `token.actions.githubusercontent.com`, set `CreateOidcProvider` to `false`.
6. Tick **"I acknowledge that AWS CloudFormation might create IAM resources
   with custom names"** and create the stack.
7. When it shows `CREATE_COMPLETE`, open the **Outputs** tab and copy
   `DeployRoleArn`.

**2. GitHub settings (Settings → Secrets and variables → Actions)**

| Kind | Name | Value |
| --- | --- | --- |
| Variable | `AWS_DEPLOY_ROLE_ARN` | the `DeployRoleArn` you copied |
| Variable | `AWS_REGION` | the region from step 1, e.g. `us-east-1` |
| Secret | `ACTION_API_KEY` | a random string of 40+ letters and digits (e.g. from a password manager); the GPT Action sends it as `X-API-Key` |
| Variable (optional) | `PUBLIC_BASE_URL` | only if you put a custom domain in front, e.g. `https://api.example.com` |

**3. Deploy**

Merge to `main`, or go to **Actions → Deploy to AWS → Run workflow**. The
run summary shows the API base URL; the workflow fails if `/health` on the
new deployment doesn't report `"storage": "s3"`. Until step 2 is done the
workflow is skipped rather than failing.

**4. Switch over**

Point the Custom GPT Action's server URL at the new base URL, run one real
PDF through it, then retire the Railway service and delete `railway.json`,
`railway.toml`, `nixpacks.toml` and `procfile`.

Deploying from your own machine instead also works if you have the AWS CLI,
SAM CLI and Docker: `sam build && sam deploy --guided`.

### Environment variables

| Variable | Purpose |
| --- | --- |
| `PUBLIC_BASE_URL` | Origin used in returned `download_url` links. Falls back to `RAILWAY_PUBLIC_URL`, then to the request's own URL |
| `ACTION_API_KEY` | If set, `/actions/generate_proposal_from_pdf` requires `X-API-Key` |
| `BOYD_S3_BUCKET` | If set, workbooks are stored in this bucket and `/download/...` redirects to a short-lived signed S3 link. If unset, they're kept on local disk (single-instance hosts only) |
| `BOYD_S3_PREFIX` | Key prefix in the bucket (default `proposals/`) |
| `BOYD_DOWNLOAD_URL_TTL_SECONDS` | Lifetime of each signed S3 link (default `300`) |
| `BOYD_OUTPUT_DIR` | Scratch / local storage directory (default `/tmp/output`) |
| `PORT` | Listen port (default `8000`) |

### Limits on Lambda

- Request bodies are capped at 6 MB, so PDFs uploaded through the web page
  (sent as base64) must be under ~4.5 MB. The GPT Action endpoint is not
  affected — it fetches the PDF from OpenAI's link.
- The first request after a quiet period takes a few extra seconds (cold start).

### Running locally

```sh
docker build -t boyd-api .
docker run -p 8000:8000 boyd-api
```

## Private ChatGPT plugin migration

The new stateless streamable HTTP MCP endpoint is `/mcp`, using the same
`ACTION_API_KEY` as the old GPT Action, but requiring a nonempty key. Configure
the plugin connection with an API key supplied in the `X-API-Key` header.
Never enter the key in chat or source control. Deploy to a staging Lambda
first; retain the existing endpoints while validating.

The tool `generate_copy_ready_proposal` accepts a single host-authorized PDF
file via OpenAI file parameters. It generates an Excel workbook with four
selectable value columns (B:E), a formula preview in F, and a separate review
sheet. In the master workbook, use Paste Special > Values at B29 for crmEstimate
or B28 for New CRM Proposal; expand the editable body using the existing
authorized workbook workflow if necessary. Keep CRM headers, formulas, tax
and escalation unchanged. Shipping and installation are entered separately.
Check warnings before releasing a client-facing document.

`BOYD_FILE_HOSTS` can contain additional exact trusted HTTPS hostnames if the
actual host-provided temporary PDF URL uses a different storage origin.
Only approve actual OpenAI-authorized file hosts; downloads do not follow
redirects and are size-limited. `BOYD_MAX_INPUT_BYTES` defaults to 30 MiB.
S3 is required for MCP, and the returned link expires after the configured TTL.
This migration does not add change order support or background jobs.

### Parser v3 regression updates

- Explicitly matched alternate rows are now included beneath the corresponding
  base item with no sign type, quantity, or extended amount. Ambiguous option
  rows are kept in the Source audit only. Multiple consecutive alternatives
  require review of the destination VE formulas; never add their prices to the
  base total.
- Source audit includes raw fabrication bullet notes for human review and
  package totals; descriptions are not a substitute for approved scope.
- Explicitly TBD installation/permitting remain blank; totals shown for known
  charges only. Missing source grand totals are flagged rather than invented.
- Use the exact nearest-dollar rounding rule. Historic proposal unit prices
  can include manually adjusted commercial values and may not match rounding.

### v4: reviewed proposal workflow

Deploy the repo as usual through its existing GitHub Actions/AWS SAM pipeline.
This adds `parse_estimate`, `review_estimate`, `generate_reviewed_proposal`
and `validate_proposal` MCP tools; the previous one-call tool remains.
The approved descriptions/exclusions workflow is in
`plugin-instructions/skills/boyd-proposal/SKILL.md` for later plugin packaging.
No separate AI API key is needed: ChatGPT reviews source data via MCP.
The generation tool accepts text-only updates by stable row ID and confirmed
source exclusion IDs. Financial values are reloaded from a private S3 snapshot.
It reopens and validates the workbook before upload; validation can be repeated
using the generated proposal ID. Review source snapshots and generation
receipts are stored in the same encrypted private S3 bucket under
`proposals/review/` and expire under the existing retention policy. IDs are
not public download links. Only users with the connection API key may call
MCP. Do not share the API key or commit it to Git.

Run `python -m unittest discover -s tests` with dependencies installed.
Deploy to a staging function first when available, then verify /health and
authenticated MCP tools/list. Keep the existing service available until the
new workflow works end-to-end. Deploying to main updates the production Lambda.

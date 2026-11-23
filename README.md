# Maharashtra Document Intelligence QC — Azure Blob SAS + corporate SSL

This package processes *only* Application IDs in the reference XLSX and follows the labelled Maharashtra layouts (new Form 7, Form 8-A, old Form 7). Content-based document detection comes first; **Gaav Namuna 12 and sowing documents are not eligible land records**. It processes ordinary, nested and application-specific ZIPs without extracting untrusted ZIP paths to disk.

## Scripts

- `mh_pipeline.py`: entry point, GPT detection, crop routing, extraction, decision rules, workbook exports, online/Batch execution and resumable state
- `mh_source_crop_geometry.py`: supplied source-aligned row cropping, with geometry fallback and an enforced Namuna 12 boundary
- `blob_sas_transport.py`: uploads JPEGs into a private Blob container, creates per-image read-only SAS URLs and optionally cleans up after all stages
- `ssl_trust.py`: validates PEM CA bundle; configures certificate verification for Requests, CURL and httpx clients
- `test_azure_ssl.py`: optional TLS connection probe (no submitted images)
- `test_blob_sas.py`: live synthetic Blob upload/read-SAS/download/delete connectivity probe (no customer records)
- `test_blob_sas_offline.py` and `test_pipeline_sas_integration.py`: simulated Blob/GPT regression tests
- `test_pipeline_offline.py`: offline extraction/decision/SSL regression tests
- `.env.example`: settings template

## Installation and configuration

Windows PowerShell:

```powershell
cd "D:\MH Document QC\Maharashtra\Script & Macros\MH_QC_Pipeline_SSL_20261122"
py -3.11 -m pip install -r requirements.txt
Copy-Item .env.example .env
notepad .env
```

In `.env`, fill in:

```ini
INPUT_ZIP_FOLDER=D:\MH Document QC\Maharashtra\Input Files\MH
REFERENCE_EXCEL=D:\MH Document QC\Maharashtra\Input Files\MH_RB_25_9_Records.xlsx
OUTPUT_DIR=D:\MH Document QC\Maharashtra\Output
AZURE_OPENAI_ENDPOINT=https://YOUR-RESOURCE.openai.azure.com/
AZURE_OPENAI_API_KEY=YOUR_API_KEY
AZURE_OPENAI_DEPLOYMENT=gpt-5.4-mini
CORPORATE_CA_BUNDLE=D:\certificates\corporate-and-public-roots.pem
PROCESSING_MODE=online
```

Your **PEM trust bundle** must include public CA roots and the corporate interception root/intermediate when required by your network. A `.cer` file must *contain PEM text*, not DER bytes. Convert DER to PEM before use. To create a combined trust file, concatenate PEM certificate blocks from an approved public trust bundle and the corporate root/intermediate. Do not include private keys. **No `verify=False`, unverified SSL context, or hostname-check bypass exists in this package.** Leave `CORPORATE_CA_BUNDLE=` blank only when system/Python default trust works.

Optional preflight:

```powershell
python test_azure_ssl.py
python -m unittest -v test_pipeline_offline.py
python mh_pipeline.py --inventory-only
```

## Run: immediate Azure OpenAI calls

```powershell
python mh_pipeline.py --mode online
```

The script runs Stage 1 completely, then Stage 2, then Stage 3. It produces:

1. `OUTPUT_DIR\Detected_Documents.xlsx` — actual page classification and per-application inventory; includes paths to page preview evidence
2. `OUTPUT_DIR\Maharashtra_QC_Decision.xlsx` — original reference columns, followed by Land record Qc, Tenant Remarks, Passbook Remarks, Geo tagging related flagging, latitude, longitude, Extracted Farmer Names, Extracted Area, Extracted Farmer Count, Extracted Area Numeric; plus `Internal_Evidence` sheet

Evidence images, crop previews and internal processing state live under `OUTPUT_DIR\_evidence` and `OUTPUT_DIR\_state` and are **not extra Excel deliverables**. For existing successful cached stages, rerunning reuses results. Use `--force` to rerun completed online stages.

## Run: Azure OpenAI Batch (optional)

In `.env` set `AZURE_OPENAI_BATCH_DEPLOYMENT_NAME` to a **real batch-enabled deployment** and `PROCESSING_MODE=azure_batch`. Run:

```powershell
python mh_pipeline.py --mode azure_batch
```

It submits Stage 1 and exits if not yet completed. Re-run the **same command** using the same `OUTPUT_DIR` to resume and advance through Stages 2 and 3. Do not delete the `_state` folder while jobs are running. `--wait` is available for polling until the stage finishes, if you choose to keep the script running. Azure Batch deployment/version support and quotas must be confirmed within your subscription.

## Stages and decisions

**Stage 1 — Detection:** One GPT vision request per source page; classify content, not filename. Outputs one detection Excel. Excludes sole Form 12 from downstream extraction. For mixed Form 7/Form 12, extraction is allowed only if the Form 12 boundary is confidently located; cropping prevents contamination.

**Python — Crop/Merge:** Uses only the Stage-1-detected eligible Form 7/8-A page, correct type-specific survey/Khata column order and supplied source geometry. Native PDF text plus local OCR support crop row selection; when no safe exact crop exists, GPT receives wider eligible context and must independently verify target row before any 'All OK' decision. Crops are evidence, not proof by themselves.

**Stage 2 — Extraction + QC:** Separate Form-7-new, Form-8-A and Form-7-old prompts and header maps. References are search hints, **not copied values**. Land fields include actual farmer names in Devanagari where possible, farmer count, original area, verified survey, subdivision and village. Bank and geotagged crop image get their own decisions. Common land is confirmed only if `सामाईक क्षेत्र`/`सामाईक खाते` applies to the target row and owner count ≥2. Shared area per farmer = area / count.

**Python — Area conversion:** `०.४९.५०` → `0.495`, `१.३४.००` → `1.34`, `१.०४.००` → `1.04`. The original extracted text is also retained.

**Stage 3 — Dependent Sahmati/Registered Tenant:** Only runs after Stage-2 results are available. Confirmed common land requires Sahmati. Confirmed farmer-name mismatch requires registered tenant document. GPT checks the uploaded paper against **independently extracted Stage-2 Land Record values** (owner names, village, survey/subdivision and area). It must validate Sahmati co-owners or tenant registration, with audit evidence. No tenant call when neither condition holds. Final business output is only the Tenant Remark.

The attached remark workbook determines customer-facing vocabulary. Internal failures/missing extraction are visible in the evidence sheet rather than being silently approved.

## Business-rule interpretation — area threshold

The source instructions contain conflicting comparisons. This implementation defaults to the conventional—and earlier shared-land example—rule `AREA_RULE=INSURED_LE_LAND`: insured area **must not exceed** the document area (or divided share). If the approval inequality in your latest written instructions was intentional, set `AREA_RULE=INSURED_GE_LAND` in `.env`; then the comparison is reversed. Both modes still divide shared area by farmer count.

## Safety and troubleshooting

- Wrong or missing trust path → startup fails clearly, **never** disables certificate verification.
- DER `.cer` renamed to `.pem` → invalid certificate bundle error; export as base64 PEM certificate first.
- Azure credential or deployment failure → check `_state` and `Internal_Evidence`, and verify deployment permissions, quotas and compatible API version.
- Rows that cannot be verified are **not** marked `All OK` by guessing values. Application IDs are retained as strings to preserve leading zeroes.
- GPT-based extraction was **not** run against these uploaded samples here because actual Azure endpoint credentials were not provided. Local inventory and offline unit tests can run without credentials.

## Azure Blob SAS transport (enabled by default)

**All GPT-bound images go through Azure Blob Storage first.** This includes
Stage 1 visual detection, Stage 2 Form 7/8-A stacked crops/full-page fallback,
passbook/blank cheque/bank statement and geo image, and Stage 3 Sahmati and
registered tenant. PDFs are **rendered to JPEG pages first**; raw PDFs are not
passed to a vision `image_url` field. The prior extraction prompts, cropping,
QC rules, Excel formats, and corporate SSL trust configuration are unchanged.

### 1. Storage configuration

Create a **private** container in an Azure Storage account. Use the existing
`AZURE_STORAGE_CONNECTION_STRING` (with `AccountKey`) or configure both
`AZURE_STORAGE_ACCOUNT_URL` and `AZURE_STORAGE_ACCOUNT_KEY`. Never paste a
storage key in Python source code. Add to `.env`:

```ini
IMAGE_TRANSPORT=blob_sas
AZURE_STORAGE_CONNECTION_STRING=DefaultEndpointsProtocol=https;AccountName=YOUR_ACCOUNT;AccountKey=YOUR_ACCOUNT_KEY;EndpointSuffix=core.windows.net
AZURE_CONTAINER_NAME=mh-qc-images
AZURE_BLOB_PREFIX=mh-document-qc
BLOB_SAS_EXPIRY_HOURS=96
DELETE_UPLOADED_BLOBS_AFTER_QC=false
CORPORATE_CA_BUNDLE=D:\Certificates\corporate-and-public-roots.pem
```

Ensure the Azure Storage account allows account-key authorization if using
this method. The script creates one **read-only SAS for each image**, valid
only over HTTPS and signed with the storage account key. It does not grant
listing, modification or deletion permissions to the GPT service. The blob
container must exist. SAS does not circumvent storage firewall/VNet rules;
Azure OpenAI's image fetcher must be able to access the blob URL. Configure
network access in consultation with your security team; do not expose farmer
images using public-container permissions. Microsoft guidance on URL vision
inputs: https://learn.microsoft.com/en-us/azure/foundry/openai/how-to/gpt-with-vision

### 2. Connection tests and execution

```powershell
python -m pip install -r requirements.txt
python test_azure_ssl.py
python test_blob_sas.py
python -m unittest -v test_pipeline_offline.py test_blob_sas_offline.py test_pipeline_sas_integration.py
python mh_pipeline.py --mode online
# OR (after configuring a supported batch deployment):
python mh_pipeline.py --mode azure_batch
```

`test_blob_sas.py` uploads a synthetic image, makes a signed read URL, checks
an HTTPS GET, and deletes **only that test image**. It does not send any
customer document to GPT. Passing the GET test proves your machine can
reach Blob, but not that Azure OpenAI's managed image fetcher can: first test
one real online GPT request before starting a large Azure batch.

### 3. SAS lifecycle and safe batch resume

The image is uploaded with a random per-run prefix and SHA-256-based name;
no original filename, farmer name, or Application ID goes into the Blob name.
A SAS is signed at the moment of *new* stage submission, not during task
construction. Batch fingerprints use stable local image references rather
than SAS text, so restarting a pending batch does not create new SAS URLs or
invalidate the fingerprint. The transient stage JSONL containing bearer URLs
is erased from disk after uploading it to the Azure Batch API. The Blob
manifest under `_state/blob_sas_uploads.json` stores blob names only, **never
SAS tokens**. Protect the `_state` folder and storage credentials from
unauthorized access. Do not publish batch input payloads containing SAS URLs.

For Azure Batch `BLOB_SAS_EXPIRY_HOURS` must be **at least 48**; default is
**96** to allow for queueing. If a batch stays queued beyond the SAS expiry,
Azure OpenAI may be unable to read images. An already-submitted batch cannot
have its SAS refreshed in place; submit a fresh batch using a **new OUTPUT_DIR**.

`DELETE_UPLOADED_BLOBS_AFTER_QC=false` is safest by default; adopt a Storage
Lifecycle Management policy to delete expired processing blobs after a suitable
retention period. If true, uploaded JPEGs belonging only to this one run are
deleted **after Stage 3 and both Excel outputs succeed**. Never delete while a
batch is in progress. `--inventory-only` does not upload any images.

For compatibility only, `IMAGE_TRANSPORT=inline_base64` restores the original
data URL behavior. With `IMAGE_TRANSPORT=blob_sas` it never embeds Base64 image
content in GPT requests.

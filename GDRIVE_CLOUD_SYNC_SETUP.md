# AUPA — Google Drive → GitHub → Cloudflare Pages Cloud Sync Setup

This workflow ([`.github/workflows/sync-from-gdrive.yml`](.github/workflows/sync-from-gdrive.yml)) pulls updated files directly from your Google Drive `My Drive / VIRA / Apps / creations / alumni / AUPA / cloudflare-deployment` folder into GitHub, then automatically pushes changes to `main` — triggering Cloudflare Pages (`https://aupa-alumni.pages.dev/`) to redeploy automatically.

Reuses the existing service account: `gdrive-github-sync@sixth-autonomy-517912-r2.iam.gserviceaccount.com` (no new Google Cloud project needed).

## GitHub Secrets Required
| Secret Name | Value |
| :--- | :--- |
| `GDRIVE_FOLDER_ID` | Google Drive Folder ID of `alumni/AUPA/cloudflare-deployment` |
| `GDRIVE_SERVICE_ACCOUNT_JSON` | Same JSON key from `gdrive-github-sync@sixth-autonomy-517912-r2.iam.gserviceaccount.com` |

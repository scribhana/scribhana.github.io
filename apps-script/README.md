# Scribhana Google Apps Script backend

This project powers Scribhana's order requests, writer/tutor applications, PYQ reports, resource reports, and the private admin dashboards. It stores submission records in Google Sheets, uploaded files in private Google Drive folders, and sends notifications to `scribhana@gmail.com`.

## Set up the Apps Script project

1. Sign in to the Google account that owns `scribhana@gmail.com` and open https://script.google.com/home/start.
2. Create a project named **Scribhana Form Backend**.
3. Replace the contents of `Code.gs` with this folder's `Code.gs`.
4. Create these four HTML files in the Apps Script project. The names are case-sensitive; paste each matching file from this folder:
   - `Index` from `Index.html`
   - `Admin` from `Admin.html`
   - `PyqAdmin` from `PyqAdmin.html`
   - `ResourceAdmin` from `ResourceAdmin.html`
5. In **Project Settings → Script properties**, set `SCRIBHANA_ADMIN_PASSWORD` to a strong, unique admin password. Do not put this password in the website repository.
6. Save the project.
7. Choose **Deploy → New deployment → Web app**.
8. Set **Execute as** to **Me** and **Who has access** to **Anyone**. This allows visitors to submit without signing in to Google; the script writes to Drive and Sheets as the project owner.
9. Deploy, approve the requested Google permissions, and copy the Web app URL ending in `/exec`.
10. Set that URL as `SCRIPT_URL` in the website's root `config.js` if it differs from the current endpoint. The public resource and PYQ pages use the same endpoint.

## Storage and privacy

The first successful submissions create the required private Google Drive and spreadsheet resources automatically. Order requests and writer/tutor applications are stored in the submissions spreadsheet; their attachments are stored in separate private Drive subfolders. PYQ papers, resource records, and user reports use their own library data stores. Files are not intended to be publicly accessible unless an administrator explicitly publishes a PYQ file.

Email notifications are sent to `scribhana@gmail.com`. Student IDs are generated from the submitted contact details so repeat submissions can be associated with the same student record.

## Updating the deployment

When changing Apps Script code or any HTML template, use **Deploy → Manage deployments → Edit → New version → Deploy** so the existing `/exec` URL serves the updated version.

## Upload limits and accepted file types

Uploads are limited to **10 MB** for order and writer submissions. Both forms currently accept PDF, DOC, DOCX, PNG, JPG/JPEG, PPT, and PPTX files. Writer applications require a handwriting sample; tutor applications require details about subjects and relevant experience.

PYQ library uploads have a separate **8 MB** limit. Keep the Apps Script project and private Drive folders under the Scribhana owner account.

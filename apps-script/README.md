# Scribhana Google Drive form backend

This backend keeps the applicant experience on Scribhana while saving attachments to your private Google Drive and emailing submission details to scribhana@gmail.com.

## One-time Google setup

1. Sign in to the Google account that owns scribhana@gmail.com and open https://script.google.com/home/start.
2. Create a project named **Scribhana Form Backend**.
3. Replace the contents of `Code.gs` with the code in this folder's `Code.gs`.
4. Click **+** next to Files, choose **HTML**, name the file exactly `Index`, and paste the contents of `Index.html`.
5. Save the project.
6. Choose **Deploy → New deployment → Web app**.
7. Set **Execute as** to **Me** and **Who has access** to **Anyone**. This lets visitors submit without signing into Google; the script writes to your Drive as you.
8. Click **Deploy**, approve the requested Drive and email permissions, and copy the Web app URL ending in `/exec`.

The first successful submission creates a private Drive folder named **Scribhana Submissions**, with **Writer Applications** and **Orders** subfolders. Files are not made public. Email notifications are sent to scribhana@gmail.com.

## Finish the website connection

Send the new Web app URL to the person maintaining the website, or replace the value of `SCRIPT_URL` in the root `config.js` with that URL. Then redeploy the website if needed.

If you change the Apps Script code later, use **Deploy → Manage deployments → Edit → New version → Deploy** so the existing /exec URL serves the updated code.

## Limits

Uploads are limited to 10 MB. Writer samples must be PDFs. Order attachments may be PDF, PNG, JPG, WEBP, DOC, or DOCX. Keep the Apps Script project and Drive folder under the Scribhana owner account.

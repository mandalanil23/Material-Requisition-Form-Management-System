# MRF Management System — Setup & Deployment Guide
## Jainco Buildcon Pvt Ltd

---

## Step 1: Create the Google Sheet

1. Go to [Google Sheets](https://sheets.google.com) and create a new blank spreadsheet
2. Rename it to **"Jainco MRF System"**
3. You do NOT need to manually create sheet tabs — the setup function will do this automatically

---

## Step 2: Open Apps Script Editor

1. In your Google Sheet, go to **Extensions → Apps Script**
2. Delete any existing code in the editor
3. Copy the entire contents of **Code.gs** and paste it into the editor
4. Click the **Save** icon (or Ctrl+S) and name the project **"MRF Backend"**

---

## Step 3: Run the Dummy Data Setup

1. In the Apps Script editor, select the function **`setupDummyData`** from the dropdown at the top
2. Click the **Run** (▶) button
3. Google will ask you to authorize the script — click **Review Permissions**, choose your account, and click **Allow**
4. Wait for the script to complete — you should see an alert saying "Setup Complete!"
5. Go back to your spreadsheet — you should now see 8 tabs with data:
   - MRF_Master, Stock_Local, Stock_Central, Contractors, Sites, Users, Config, EmailLog

---

## Step 4: Deploy as Web App

1. In the Apps Script editor, click **Deploy → New deployment**
2. Click the gear icon next to "Select type" and choose **Web app**
3. Configure:
   - **Description:** "MRF System v1.0"
   - **Execute as:** "Me" (your Google account)
   - **Who has access:** "Anyone" (for testing; restrict later for production)
4. Click **Deploy**
5. **Copy the Web App URL** — it looks like: `https://script.google.com/macros/s/AKfyc.../exec`
6. Click **Done**

---

## Step 5: Connect the HTML Frontend

1. Open **MRF_System.html** in your browser (double-click the file)
2. Log in as **Admin** (username: `admin`, password: `admin@123`)
3. Go to **Settings** (gear icon in sidebar)
4. Paste the Web App URL into the **"Google Apps Script Web App URL"** field
5. Enter notification email addresses (comma-separated)
6. Click **Save Settings**
7. The yellow "Demo Mode" banner should disappear

---

## Step 6: Test the Email Approval Flow

1. Go to **New MRF Request** and fill out a test form
2. Select a contractor, site, add items, set priority, and submit
3. Check the email inbox (for the address configured in Config sheet)
4. You should receive an HTML email with MRF details
5. Click the green **"Approve This MRF"** button in the email
6. A new page will confirm the approval
7. Check the MRF_Master sheet — the status should now be "Approved"

**Note:** Google has a daily email quota (100/day for free accounts, 1500/day for Workspace). For testing, use your own email.

---

## Step 7: Hosting Options

### Option A: Local File (Simplest)
- Just double-click MRF_System.html to open in any browser
- Works fully offline in demo mode
- Save to a shared network drive for team access

### Option B: GitHub Pages (Free)
1. Create a GitHub repository
2. Upload MRF_System.html as `index.html`
3. Go to repo Settings → Pages → Source: main branch
4. Your site will be live at `https://yourusername.github.io/repo-name`

### Option C: Google Sites
1. Go to [Google Sites](https://sites.google.com)
2. Create a new site
3. Add an "Embed" block and paste the full HTML (or host the file and embed the URL)

### Option D: Any Static Web Host
- Netlify, Vercel, Firebase Hosting, or any web server
- Just upload the single HTML file

---

## Step 8: Troubleshooting

### CORS Errors
- The Web App must be deployed with **"Anyone"** access
- After changing Code.gs, always create a **New Deployment** (not just "Manage Deployments")
- Clear browser cache after updating the Web App URL

### Email Not Sending
- Check Google's daily email quota (100 for free, 1500 for Workspace)
- Verify the email addresses in the Config sheet
- Check the EmailLog sheet for error entries
- Run the script manually in the editor to see error logs (View → Execution log)

### Permission Errors
- Re-authorize: In Apps Script editor, Run → Run function → authorize again
- Make sure the deployment is set to **Execute as: Me**

### Data Not Loading
- Ensure sheet tab names match exactly: `MRF_Master`, `Stock_Local`, `Stock_Central`, etc.
- Check that the Web App URL ends with `/exec` (not `/dev`)
- Open browser DevTools (F12) → Console to see fetch errors

### Updating the Backend
- After any changes to Code.gs, you must create a **New Deployment**
- Old deployment URLs stop working after a new version is published
- Update the URL in Settings on the frontend after redeploying

---

## Login Credentials (Demo)

| Role    | Username  | Password   | Access Level |
|---------|-----------|------------|--------------|
| Admin   | admin     | admin@123  | Full access  |
| Manager | manager   | mgr@123    | Dashboard, MRF, Approval, Reports |
| User    | —         | —          | New MRF only (click "Continue as User") |

---

## Architecture Overview

```
┌──────────────────┐     fetch()     ┌──────────────────────┐
│  MRF_System.html │ ◄─────────────► │  Google Apps Script   │
│  (Frontend)      │   JSON API      │  (Code.gs Backend)    │
│                  │                  │                       │
│  - HTML5/CSS3/JS │                  │  doGet() / doPost()   │
│  - Chart.js      │                  │  ↕                    │
│  - Demo Mode     │                  │  Google Sheets (DB)   │
│  - LocalStorage  │                  │  ↕                    │
└──────────────────┘                  │  Gmail (Emails)       │
                                      └──────────────────────┘
```

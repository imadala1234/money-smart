# Money Smart

Family pocket-money app for Suryansh and Subhash, managed by Nanna (and Amma).

- App: https://imadala1234.github.io/money-smart/ (open your personal link, then enter your PIN)
- Server: Google Apps Script (`Code.gs`) inside the "Money Smart Data" Google Sheet in sm466991234@gmail.com
- Data: `money-smart-data.json` in that Google Drive. The Sheet's **Activity** and **Balances** tabs are a readable copy, refreshed daily.

## Server setup (one time)
1. In Google Sheets (sm466991234@gmail.com) create a sheet called **Money Smart Data**.
2. Extensions → Apps Script. Replace everything with `Code.gs`, save.
3. Choose `setup` and press Run. Allow access when asked.
4. Deploy → New deployment → Web app. Execute as **Me**, Who has access **Anyone**. Deploy and copy the URL ending in `/exec`.
5. Put that URL in `config.js`.
6. The **Links** tab in the sheet has each person's private link.

After changing `Code.gs`: Deploy → Manage deployments → edit → Version: **New version** → Deploy.

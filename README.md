# Omar Workspace – Keturah PMC

App launcher for Omar Itani, Program Manager – Keturah PMC. Live at https://aihub08famrepo.github.io/omar-workspace/

Apps are kept in a Google Sheet through a Google Apps Script web app (`apps-script/Code.gs`).

## Connect the sheet (one time)
1. Create a Google Sheet named **Omar Workspace**.
2. **Extensions → Apps Script**, paste `apps-script/Code.gs`, save.
3. Choose `setup` in the function list and click **Run** (approve permissions). This creates the **Apps** tab with the starting apps.
4. **Deploy → New deployment → Web app**: Execute as **Me**, Who has access **Anyone**. Copy the link ending in `/exec`.
5. Paste the link into `config.js` and commit.

Anyone with the page can add, edit or delete apps, same as the Grace workspace.

Prepared by Lady Grace Muana, Document Controller – Keturah PMC.

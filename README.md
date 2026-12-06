# PanelBoard Auto Doc Fetch

A local Python/Streamlit dashboard for importing schedules, preparing the document database, matching curve and instruction documents, and assembling bookmarked PDFs.

## Tools Hub

The app opens to a central Tools Hub. Choose **PanelBoard Auto Doc Fetch** to enter its dedicated workflow, then use **Tools** at the top to return to the hub. PDF package history is also available from the hub. New tools can be added as separate workspaces with their own inputs and workflow; **SWDB** is listed as planned and will be enabled once its requirements are defined.

## Run locally

`app.py` is the application entry point and routes between feature pages.
Feature code is organized under `components/`: the Tools Hub is in
`components/home/`, the PanelBoard workflow is in `components/panelboard/`,
PDF history is in `components/history/`, and shared styling is in
`components/shared/`.

1. Install Python 3.11 or newer.
2. Open a terminal in this folder and run:

   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   python -m pip install -r requirements.txt
   python -m streamlit run app.py
   ```

3. In the dashboard, load the document-database workbook from its local path (the current workbook path is prefilled; a folder with multiple workbooks lets you choose one). You can also switch to manual upload. Upload the panel schedule separately each time you import a new sheet; its location is not fixed.

The database workbook should contain the curve sheets and, where used, `Doc_Instruction`, `Doc Instruction Tech Data`, `Meters Instruction`, `Meters Tech Data`, and `Divider` sheets. The schedule workbook is read from columns E, F, G, I, and J, consistent with the VBA workflow. After importing, the `Summary` sheet appears in an editable dashboard grid; save the edits there to include them in the processed workbook download.

After an IL or TD matching run, Step 2 shows matched, not-matched, and skipped counts with separate result tables. Each row includes the schedule fields, match status, selected bookmark, and match reason.
For electronic trip units, slash-separated amp options can match any listed option; when the database rating cell differs, an explicit amp rating in the curve bookmark is also considered.

Database loading, workbook refresh/import, duplicate cleanup, matching, Summary edits, and PDF merging display a percentage progress bar beneath the action button. Progress follows workbook rows or PDF documents processed and the final save steps. On completion, the bar is replaced by a success checkmark and the buttons remain available for the next action. Browser download buttons use the browser's own download progress because the dashboard cannot observe the transfer percentage.

**Refresh database** rereads and cleans the loaded database, then clears the current schedule `Summary`, match results, and merged-PDF download. Upload and import the panel schedule again before matching. If using manual upload, upload the database workbook again to include changes saved outside the dashboard. Formula-derived match fields are read from the saved workbook values, and the refreshed output is set to recalculate when opened in Excel.

Each new dashboard session clears prior workflow state and loads the document database without any previously saved `Summary`, so upload the current schedule and import it again. The database workbook is not modified; its knowledge sheets remain loaded while the old Summary is removed only from the dashboard's working copy. Formula-derived curve fields are read from the workbook's saved calculation results, so save formula updates in Excel before processing. Processing `.xlsm` files may remove unsupported Excel shapes or drawings from the downloaded copy.

PDF merging can resolve SharePoint links against the local OneDrive-synced library folder configured under Step 3. Keep the referenced files available in that folder; if no local copy is found, the app still tries the SharePoint URL and requires the Windows session to have appropriate network access.
The synced PDF folder path can be edited directly in the dashboard. Windows and OneDrive permissions continue to control access to the actual folder.

The **History** button at the top lists completed PDF packages and lets you download a package again or download all archived packages as one ZIP. Package files are kept locally in `%LOCALAPPDATA%\PanelBoardAutoDocFetch\packages`, with their history in `%LOCALAPPDATA%\PanelBoardAutoDocFetch\pdf_history.sqlite3`. This archive is separate from the fresh working state; source paths are not copied. The **About this tool** popover is at the bottom of the dashboard. Authenticated SharePoint/OneDrive links must be accessible to the Windows account running the app; the app does not bypass sign-in.

Run focused tests with:

```powershell
python -m unittest discover -s tests -v
```

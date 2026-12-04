# Roamly

A trip planner with an itinerary, map, budget, journal and collaborative editing. Live at https://aarjav11-ux.github.io/roamly/

## Connect Google Sheets (live collaboration)

1. Create a new Google Sheet (sheets.new) and name it "Roamly trips".
2. **Extensions → Apps Script**. Delete the starter code, paste in [`sheets/Code.gs`](sheets/Code.gs), and save.
3. **Deploy → New deployment →** gear icon **→ Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone**
4. Click **Deploy**, approve the permissions it asks for, then copy the **Web app URL** (ends in `/exec`).
5. In Roamly, click **👥 Collaborate**, paste the URL, click **Test connection**, tick **Sync this trip**, and click **Save**.
6. Send the **Collaborate link** to your tripmates. Everyone edits the same trip, and changes appear within about 5 seconds.

The sheet gets three tabs: **Trips** (the raw data), **Expenses** and **Itinerary** (readable copies for filtering or charts).
Don't edit the Trips tab by hand.

**Privacy:** anyone with the web app URL or a collaborate link can read and edit trips. File attachments are never uploaded.
If two people save at the same moment, the second person sees the first person's version and is asked to redo their last edit.

If you change `Code.gs` later, use **Deploy → Manage deployments → Edit → New version** so the URL stays the same.

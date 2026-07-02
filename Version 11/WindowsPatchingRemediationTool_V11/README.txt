# ==============================================================================
# WINDOWS PATCH REMEDIATION TOOL  --  HOW IT WORKS 
# ==============================================================================
#
# PURPOSE
#   This tool automates the monthly Windows patching workflow end to end:
#   it reads patching incidents, finds the affected machines, patches them,
#   pulls the compliance result back from Tableau reports, and records everything in
#   one Master Dashboard Excel file. An engineer can run the whole cycle or
#   any single step from a simple numbered menu.
#
# ------------------------------------------------------------------------------
# THE OVERALL FLOW (START TO FINISH)
# ------------------------------------------------------------------------------
#
#   0) EXPORT INCIDENTS FROM SERVICENOW (manual, done by the Analyst)
#        - In ServiceNow, export the open patching tickets as "Incident.xlsx".
#        - Place that file in the Input folder. Each ticket describes the
#          machine (Computer Name) and what is overdue (the patch/control).
#        - This file is the starting fuel for the whole tool.
#
#   1) EXTRACT HOSTNAMES  (Menu Option 1)
#        - Reads Incident.xlsx.
#        - Pulls the Computer Name out of each ticket description.
#        - Maps each ticket to the correct CSEC Control using a 4-tier engine:
#            Explicit CSEC code -> Exact text -> Fuzzy text -> Keyword scoring.
#        - Writes the result to Hostnames.xlsx
#          (columns: Incident, Hostname, Description, ControlName).
#        - Also lists the unique controls on the "Download Dataset from Tableau"
#          tab so you know which datasets to pull later.
#
#   2) PING HOSTS  (Menu Option 2)
#        - Pings every extracted machine once.
#        - Marks each host Online or Offline and saves it to the Ping file.
#        - This decides which machines are reachable for patching.
#
#   3) FULL RUN  (Menu Option 3)  <-- the recommended one-click cycle
#        - Runs Stages 1 -> 2 -> 3(TS) -> 4(Rename & Refresh) -> 5(Save) in order.
#        - In plain terms: extract hosts, ping them, patch the online ones,
#          pull the Tableau results, refresh control status, and save the
#          dashboard. Creates a brand new Run Cycle ID for this cycle.
#
#   4) TS EXECUTION - BATCH  (Menu Option 4)
#        - Runs the patch script (UpdateCycle) on ALL online hosts from the
#          ping list, one after another.
#        - Reads the actual terminal output of each run to confirm every step
#          truly completed (not just the exit code). Marks Success / Failed /
#          Skipped and writes work notes. Also creates a new Run Cycle ID.
#
#   5) TS EXECUTION - SINGLE HOST  (Menu Option 5)
#        - Same patch logic as Option 4, but for ONE hostname you type in.
#        - Useful for retrying a single failed machine. Shows the live output
#          on screen and updates that host's row in the dashboard.
#
#   6) AUTO-RENAME & REFRESH  (Menu Option 6)
#        - After you download the fresh dataset files from Tableau, this:
#            a) Renames each raw export using the CSEC code found inside it.
#            b) Checks all expected dataset files are present.
#            c) Refreshes the "Ctrl Stts Cd" (GREEN/RED/etc.) for the latest run.
#        - Does NOT create a new Run Cycle ID (it reuses the latest one).
#          Use this to re-check compliance after patching, without re-patching.
#
#   7) WEEKLY REPORT  (Menu Option 7)
#        - Builds a one-row summary of the latest run at the incident level:
#          total tickets, online/offline, TS success/failed/skipped, GREEN/RED
#          counts, reboots pending, and a "Fully Resolved" figure.
#        - Newest report row is always kept on top for quick status reporting.
#
#   8) RESTORE LAST BACKUP  (Menu Option 8)
#        - The dashboard is auto-backed up before every save. This restores the
#          most recent backup in one click if something looks wrong.
#
#   9) PATCH AUTOMATION HELPER  (Menu Option 9)  -- a sub-menu of utilities
#        1 - Configure Time Zone   (sets the zone used for the Run Cycle ID)
#        2 - Extract Site Code & Region  (scans datasets, logs new codes)
#        3 - Build Unified Inventory     (full host inventory rebuild)
#        4 - Reboot Status Check         (single or batch pending-reboot check)
#        5 - Log Scanner                 (scans SCCM/WU/CBS logs for known errors
#                                          and can collect them for offline review)
#        6 - Collect SCCM Logs           (copies patch logs without scanning)
#
#   STARTUP - MONTHLY ARCHIVE (automatic, every launch)
#        - If the latest run cycle belongs to a previous month, the old
#          dashboard is moved to the Archive folder as
#          Master_Dashboard_MMMyyyy.xlsx and a fresh blank one is created.
#
# ------------------------------------------------------------------------------
# THE MASTER DASHBOARD FILE (Master_Dashboard.xlsx)  --  SHEET LAYOUT
# ------------------------------------------------------------------------------
#
#   This single workbook is the source of truth. It contains these tabs:
#
#   [1] Dashboard  --  the main working sheet, one row per Incident+Host+Control
#        Columns:
#          Run Cycle              - unique ID of the run (e.g. 20260701-0930-IST)
#          Incident               - ServiceNow ticket number
#          Hostname               - target machine
#          Control Name           - the CSEC control being remediated
#          Ctrl Stts Cd           - compliance result from Tableau: GREEN / RED / blank
#          Ping Status            - Online / Offline at run time
#          TS Result              - Success / Failed / Skipped / Manual Action required
#          Reboot Status          - Reboot Pending / Not Pending / High Uptime / Unknown
#          Execution Status       - short reason/outcome of the patch attempt
#          Terminal Output        - the actual captured output from the patch run
#                                   (used to VERIFY each SCCM/WU step really ran)
#          Control Status Summary - heartbeat date, OS build, and control code
#                                   pulled from the Tableau dataset during refresh
#          TS Summary             - human-readable work notes (paste-ready for the ticket)
#          Uptime                 - how long the machine has been up
#          Timestamp              - when the row was written
#          Remarks                - free notes (also used for Manual Action KB refs)
#        (Rows are grouped by Run Cycle + Hostname with Excel +/- outlines, and
#         status cells are color-coded: green=GREEN, red=RED, etc.)
#
#   [2] Download Dataset from Tableau  --  checklist of the unique Control Names
#        for the latest run, so you know exactly which datasets to pull.
#
#   [3] Green Summary  --  latest run only; the clean "ready to close" view.
#        Columns: Run Cycle, Incident, Hostname, Description Count, Ctrl Stts Cd,
#                 Control Name, Remark, Action Taken, Closure Remark, Note Updated On.
#        A host appears here only if ALL its controls are GREEN (no RED/AMBER).
#
#   [4] Green History  --  the audit trail of green hosts over time.
#        Same columns as Green Summary, plus a "Captured On" timestamp so each
#        Option 6 refresh adds a new dated snapshot instead of overwriting.
#        Your Action Taken / Closure Remark notes carry forward automatically.
#
#   [5] WeeklyReport  --  one summary row per run (see Option 7), newest on top.
#
#   [6] GreenSummaryNotes  --  hidden helper sheet that stores your manual
#        remarks by Incident+Hostname so they survive every rebuild.
#
# ------------------------------------------------------------------------------
# WHY THIS TOOL EXISTS (THE SHORT VERSION)
# ------------------------------------------------------------------------------
#   Patching hundreds of machines from ServiceNow tickets by hand is slow and
#   error-prone. This tool turns that into a repeatable, auditable process:
#   one file holds the plan, the patch result, the compliance proof, the work
#   notes for the ticket, and the history -- all color-coded and backed up.
# ==============================================================================

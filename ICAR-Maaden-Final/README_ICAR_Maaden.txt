ICAR for Maaden (AMP-III + PAP) - production setup, step by step                       Dimension Software, 29 Nov 2026
====================================================================================================================
WHAT GETS INSTALLED WHERE
  Database   No new database. The ICAR tables, views, procedures and triggers are added to the EXISTING Asset Intellect
             database AIPortal on DC3-DBAS-LOBA (the one behind AI data source 1 'AssetIntellect-Portal').
             The ICAR tables start EMPTY (no demo / test data). Only the lookup lists are filled: settings, the 2 sites
             (AMP3, PAP), stages, classifications, pick lists, area map.
  Users      The owner drop-downs list every active Asset Intellect user PLUS every MAADEN domain user (enabled, with an
             e-mail address) copied from Active Directory into dbo.ICAR_Alarm_Directory by -Action SyncUsers and then every
             morning by the daily task. People who leave AD are switched off in the list (never deleted).
  Re-assign  Changing the Owner of an Open / In progress / Awaiting MOC ICAR e-mails the NEW owner ("Action assigned",
             AMS Champion copied); My tasks and the due-date e-mails follow the new owner automatically.
  Alarms     Read from the alarm database ASPortal on the same SQL Server (_MaadenAMP3_DCS_ProcessAlarmsAMP3_2, _Maaden_DCS_ProcessAlarms_1).

THE 3 SCHEDULED TASKS                                   WHAT THEY RUN
  1 ICAR - E-mail owners (AI SMTP)                     nothing (SQL trigger + Asset Intellect SMTP + the HTML template)
       sends N1 "Action assigned" when an ICAR is opened / re-assigned (to the owner, cc AMS Champion)
       sends N2 "Due TODAY" on the due date (to the owner)
  2 ICAR - Daily due-date check        07:00 daily     Invoke-IcarScheduler.ps1 -Mode DueToday     (queues the N2 e-mails)
  3 ICAR - Weekly top-10 bad actors    06:00 Monday    Invoke-IcarScheduler.ps1 -Mode WeeklyDrafts (top-10 per site -> Drafts)
  Tasks 2 and 3 call the SAME script file with a different -Mode. Task 1 needs no script.

FILES
  ICAR-Maaden.ps1                  run on your PC: Check / Install / Links / WeeklyDrafts / Status (SQL runs as svc_DSApps)
  ICAR_Maaden_Install.sql          the database build, read by ICAR-Maaden.ps1 (keep both in the same folder)
  ICAR_Maaden_Hashes.json          fingerprints used by Install to prove the code = the tested ENG build
  ICAR_Pages_Maaden.json           the pages (AI tab import)
  ICAR_Scheduled_Tasks_Maaden.json the 3 tasks (AI scheduling engine import)
  Invoke-IcarScheduler.ps1         the script tasks 2 and 3 run, on the scheduling-engine server
  ICAR_Owner_Email_Template.html   the e-mail layout task 1 uses, on the scheduling-engine server

====================================================================================================================
STEP 1  DATABASE  (your PC on the Maaden network, ~1 minute)
   Copy the package folder to the PC, open PowerShell in that folder:
       Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass -Force
       .\ICAR-Maaden.ps1 -Action Check   
       .\ICAR-Maaden.ps1 -Action Install 
   - You are asked for the svc_DSApps password in a Windows prompt (never stored). It is checked with AD first; a wrong
     password stops before SQL and a locked account is reported. Only the SQL connection runs as svc_DSApps.
   - Check changes nothing: shows the account, its rights, the AI user count and whether both alarm tables can be read.
   - Install is all-or-nothing (one transaction). Expect:
         Installed: 68 of 68 batches committed.
         Code check: 26 of 26 procedures / views / functions / triggers identical to the tested ENG build.
     followed by the list of ICAR objects and row counts. Safe to re-run (keeps tables and settings, refreshes code).

STEP 1b  OWNER LIST = ALL MAADEN DOMAIN USERS  (same PowerShell window)
       .\ICAR-Maaden.ps1 -Action SyncUsers
   Reads the enabled MAADEN users with an e-mail address from Active Directory into dbo.ICAR_Alarm_Directory and shows how
   many are now in the owner drop-downs. The daily task repeats this every morning. To limit the list (an OU or an AD
   group) change DirectorySearchRoot / DirectoryFilter in dbo.ICAR_Alarm_Config and run it again.

STEP 2  PAGES  (Asset Intellect, as an AI admin)
   - Open the element / content where ICAR should live -> Import tabs -> ICAR_Pages_Maaden.json. It adds:
        ICAR - Drafts               4 tiles; weekly top-10 drafts + manual drafts; New ICAR / Open ICAR forms; rows coloured by priority
        ICAR - My tasks             4 tiles; the signed-in owner's ICARs, Move to next stage, actions history
        ICAR - Open ICARs           4 tiles; manager / champion queue, Verify / Close ICAR, actions history
        ICAR - Closed               4 tiles; closed / cancelled / rejected with date filter, actions history
        ICAR - Manager performance  6 tiles; 6 charts - pipeline by stage, workload by owner, bad-actor type,
                                    ICARs by plant, ICARs by alarm priority, closure performance by owner
                                    (click any bar -> the ICARs behind it); "Needs attention" list
        slide-outs: New draft, Open draft, Close verified ICAR, Discussion, KPI details
     plus the 6 ICAR SQL editor forms, the colour rules and the wiki set "ICAR - Record discussions".
   - Everything uses data source 1 'AssetIntellect-Portal' (if the import asks to map a data source, pick that one).
   - Tab roles: e.g. Drafts / Open ICARs / Manager performance -> Admin, Manager, Supervisor; My tasks / Closed -> all users.
   - Data source 1 must be able to INSERT / UPDATE dbo.ICAR_Alarm_Record and dbo.ICAR_Alarm_Note (the forms save through
     it). If a form shows a permission error: db_datareader + db_datawriter + EXECUTE on AIPortal for that account.

STEP 3  E-MAIL LINKS  (your PC, after step 2)
   Open the three pages in the browser, copy each URL (each has &tabId=...), then:
       .\ICAR-Maaden.ps1 -Action Links -DraftsUrl "<Drafts URL>" -MyTasksUrl "<My tasks URL>" -OpenIcarsUrl "<Open ICARs URL>"

STEP 4  FILES ON THE SCHEDULING-ENGINE SERVER
   Pick your folder, e.g. C:\ICAR, and copy into it:
       Invoke-IcarScheduler.ps1
       ICAR_Owner_Email_Template.html
   If the files came by e-mail / download: right-click -> Properties -> Unblock (or Unblock-File <path>).
   Check the SQL name / database at the top of Invoke-IcarScheduler.ps1: DC3-DBAS-LOBA / AIPortal.
   Optional test on the engine server, AS THE ENGINE'S ACCOUNT (it changes nothing when no ICAR is due today):
       powershell -ExecutionPolicy Bypass -File C:\ICAR\Invoke-IcarScheduler.ps1 -Mode DueToday
       -> log C:\ICAR\Logs\ICAR_DueToday_<date>.log ends with "exit 0"

STEP 5  SCHEDULED TASKS  (Asset Intellect > Scheduling engine > Import -> ICAR_Scheduled_Tasks_Maaden.json)
   Then edit the 3 imported tasks:
   Task 1  ICAR - E-mail owners (AI SMTP)
       Delivery: HTML template path -> C:\ICAR\ICAR_Owner_Email_Template.html (your folder, FULL path)
                 SMTP setting -> Maaden's AI SMTP setting; From address if your setting needs one
       Trigger:  SQL "new record" on dbo.ICAR_Alarm_MailQueue_V, data source 1 - leave as is
   Task 2  ICAR - Daily due-date check   and   Task 3  ICAR - Weekly top-10 bad actors to Drafts
       Action (PowerShell, inline): change ONE line to your folder:
                 $ScriptFolder = 'C:\ICAR'
       Trigger:  Daily 07:00 / Monday 06:00 (engine server time) - change if you want
   The daily / weekly scripts connect to SQL as the ENGINE's Windows account (Integrated Security). That account needs on
   AIPortal: db_datareader, db_datawriter, EXECUTE; and SELECT on the alarm database. If the engine runs as svc_DSApps,
   nothing else is needed.

STEP 6  FIRST DRAFTS NOW  (your PC)
       .\ICAR-Maaden.ps1 -Action WeeklyDrafts
   Screens the last 7 days, shows the run result and the drafts per site (up to 10 per site; fewer if fewer alarms qualify).
   Running it again for the same week does not duplicate. Open ICAR - Drafts. From then on task 3 does it every Monday.

STEP 7  CHECK E-MAIL  (first real assignment)
   Open a draft from the Drafts page with yourself as owner -> the "Action assigned" e-mail arrives within a minute or two.

====================================================================================================================
LOGGING - where to look
   Every screening / daily run   dbo.ICAR_Alarm_Run (RunType, PeriodEnd, Status, Message, counts)   -> .\ICAR-Maaden.ps1 -Action Status
   Script log (tasks 2, 3)       <engine server> C:\ICAR\Logs\ICAR_DueToday_yyyyMMdd.log / ICAR_WeeklyDrafts_yyyyMMdd.log
                                 (change with -LogFolder in the task's call line if you want it elsewhere)
   Task history                  Scheduling engine > task > history: exit code 0 = OK, 4 = run failed (see the log),
                                 18456 login failed, 4060 can't open database, 229 permission missing
   Every e-mail                  dbo.ICAR_Alarm_Notification (what was queued, to whom, when) + task 1 history (what was sent)
   Every ICAR change             dbo.ICAR_Alarm_Note (stage actions) and dbo.ICAR_Alarm_Event (field / stage changes)

SWITCHES  (dbo.ICAR_Alarm_Config)
   NotificationsEnabled 1/0   owner e-mails on / off
   ReminderDays 0             N2 on the due date ("Due TODAY"); 2 = two days before
   EnforceRoles 0             page rights decide who may move an ICAR; 1 = only the roles in ICAR_Alarm_Transition
                              (then map people in ICAR_Alarm_UserRole first)

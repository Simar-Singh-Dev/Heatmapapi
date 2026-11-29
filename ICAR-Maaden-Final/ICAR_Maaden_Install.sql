/* =====================================================================================================================
   Maaden alarm ICAR (AMP-III and PAP) - schema, seed data, workflow rules, weekly screening, notifications
   Dimension Software, 29 Nov 2026 - production build, identical code to the tested ENG system (manager verification + action reset included). Workflow = AMP-III_ICAR_Workflow_Configuration.xlsx.
   Re-runnable: tables are created only when missing, seed rows only added when missing (site settings you changed are
   kept), views / functions / procedures / triggers are (re)created.  Everything runs in ONE transaction.
   ===================================================================================================================== */
SET NOCOUNT ON;
IF DB_NAME() IN ('master','model','msdb','tempdb') THROW 51000, 'Run this in the AI database, not a system database.', 1;
GO

/* ---------- 1. Tables ---------- */
IF OBJECT_ID('dbo.ICAR_Alarm_Config','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_Config (
    Name        nvarchar(100)  NOT NULL CONSTRAINT PK_ICAR_Alarm_Config PRIMARY KEY,
    Value       nvarchar(1000) NULL,
    Description nvarchar(1000) NULL);

IF OBJECT_ID('dbo.ICAR_Alarm_Site','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_Site (
    Site          nvarchar(20)  NOT NULL CONSTRAINT PK_ICAR_Alarm_Site PRIMARY KEY,
    PlantName     nvarchar(100) NOT NULL,
    NumberPrefix  nvarchar(30)  NOT NULL,
    SourceSynonym sysname       NOT NULL,
    AreaMatch     nvarchar(20)  NOT NULL CONSTRAINT DF_ICAR_Alarm_Site_AreaMatch DEFAULT ('Left5'),
    Enabled       bit           NOT NULL CONSTRAINT DF_ICAR_Alarm_Site_Enabled DEFAULT (1),
    Ordering      int           NOT NULL CONSTRAINT DF_ICAR_Alarm_Site_Ordering DEFAULT (0));

IF OBJECT_ID('dbo.ICAR_Alarm_Status','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_Status (
    Status          nvarchar(30)  NOT NULL CONSTRAINT PK_ICAR_Alarm_Status PRIMARY KEY,
    Ordering        int           NOT NULL,
    Meaning         nvarchar(400) NULL,
    IsFinal         bit           NOT NULL,
    IsOutstanding   bit           NOT NULL,   -- still needs workflow work (Draft .. Verified)
    IsCommitted     bit           NOT NULL,   -- counts as assigned corrective work (not Draft / Rejected / Cancelled)
    OverdueEligible bit           NOT NULL,   -- the overdue clock runs (Open, In progress, Awaiting MOC)
    Colour          nvarchar(10)  NOT NULL,
    Notification    nvarchar(10)  NULL);

IF OBJECT_ID('dbo.ICAR_Alarm_Transition','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_Transition (
    FromStatus nvarchar(30)  NOT NULL,
    ToStatus   nvarchar(30)  NOT NULL,
    Roles      nvarchar(200) NOT NULL,        -- comma list of ICAR roles allowed to make the move (Owner = the named owner)
    CONSTRAINT PK_ICAR_Alarm_Transition PRIMARY KEY (FromStatus, ToStatus));

IF OBJECT_ID('dbo.ICAR_Alarm_Classification','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_Classification (
    Classification nvarchar(60)   NOT NULL CONSTRAINT PK_ICAR_Alarm_Classification PRIMARY KEY,
    Finding        nvarchar(400)  NULL,
    ChangeRoute    nvarchar(60)   NULL,
    ActionType     nvarchar(60)   NULL,
    OwnerRole      nvarchar(80)   NULL,
    DueDays        int            NULL,
    ClosurePoint   nvarchar(400)  NULL,
    Verification   nvarchar(1000) NULL,
    RequiredWeeks  int            NOT NULL CONSTRAINT DF_ICAR_Alarm_Class_Weeks DEFAULT (1),
    CreatesIcar    bit            NOT NULL CONSTRAINT DF_ICAR_Alarm_Class_Creates DEFAULT (1),
    AutoPrecedence int            NULL,     -- weekly run: lower = checked first; NULL = never set automatically
    Ordering       int            NOT NULL CONSTRAINT DF_ICAR_Alarm_Class_Ordering DEFAULT (0));

IF OBJECT_ID('dbo.ICAR_Alarm_PickList','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_PickList (
    ListName nvarchar(40)  NOT NULL,
    Value    nvarchar(100) NOT NULL,
    Ordering int           NOT NULL,
    CONSTRAINT PK_ICAR_Alarm_PickList PRIMARY KEY (ListName, Value));

IF OBJECT_ID('dbo.ICAR_Alarm_UserRole','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_UserRole (
    ID          int IDENTITY(1,1) NOT NULL CONSTRAINT PK_ICAR_Alarm_UserRole PRIMARY KEY,
    Username    nvarchar(256) NOT NULL,              -- as AI shows it (DOMAIN\user)
    DisplayName nvarchar(200) NULL,
    Email       nvarchar(256) NULL,
    Role        nvarchar(40)  NOT NULL,              -- Administrator, Champion, ART, Owner, Manager, ProcessSafety, Reliability, Viewer
    Site        nvarchar(20)  NULL,                  -- NULL = every site
    Enabled     bit           NOT NULL CONSTRAINT DF_ICAR_Alarm_UserRole_Enabled DEFAULT (1),
    CreatedOn   datetime      NULL CONSTRAINT DF_ICAR_Alarm_UserRole_CreatedOn DEFAULT (GETDATE()),
    CreatedBy   nvarchar(256) NULL,
    ModifiedOn  datetime      NULL,
    ModifiedBy  nvarchar(256) NULL,
    CONSTRAINT CK_ICAR_Alarm_UserRole_Role CHECK (Role IN ('Administrator','Champion','ART','Owner','Manager','ProcessSafety','Reliability','Viewer')));
IF EXISTS (SELECT 1 FROM sys.check_constraints WHERE name = 'CK_ICAR_Alarm_UserRole_Role' AND definition NOT LIKE '%Approver%')
    ALTER TABLE dbo.ICAR_Alarm_UserRole DROP CONSTRAINT CK_ICAR_Alarm_UserRole_Role;
IF NOT EXISTS (SELECT 1 FROM sys.check_constraints WHERE name = 'CK_ICAR_Alarm_UserRole_Role')
    ALTER TABLE dbo.ICAR_Alarm_UserRole ADD CONSTRAINT CK_ICAR_Alarm_UserRole_Role
        CHECK (Role IN ('Administrator','Champion','ART','Approver','Owner','TeamMember','Manager','ProcessSafety','Reliability','Viewer'));

IF OBJECT_ID('dbo.ICAR_Alarm_AreaMap','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_AreaMap (
    Site      nvarchar(20)  NOT NULL,
    Code      nvarchar(10)  NOT NULL,
    AreaGroup nvarchar(60)  NOT NULL,
    Area      nvarchar(200) NOT NULL,
    CONSTRAINT PK_ICAR_Alarm_AreaMap PRIMARY KEY (Site, Code));

IF OBJECT_ID('dbo.ICAR_Alarm_Counter','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_Counter (
    Site   nvarchar(20) NOT NULL,
    Yr     int          NOT NULL,
    LastNo int          NOT NULL,
    CONSTRAINT PK_ICAR_Alarm_Counter PRIMARY KEY (Site, Yr));

IF OBJECT_ID('dbo.ICAR_Alarm_Record','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_Record (
    ID                    int IDENTITY(1,1) NOT NULL CONSTRAINT PK_ICAR_Alarm_Record PRIMARY KEY,
    IcarNo                nvarchar(30)   NULL,
    Site                  nvarchar(20)   NOT NULL,
    Status                nvarchar(30)   NOT NULL CONSTRAINT DF_ICAR_Alarm_Record_Status DEFAULT ('Draft'),
    MADB_ID               nvarchar(50)   NULL,
    PITag                 nvarchar(256)  NOT NULL,
    DCSTag                nvarchar(256)  NULL,
    AlarmCondition        nvarchar(100)  NULL,
    Description           nvarchar(512)  NULL,
    AreaGroup             nvarchar(60)   NULL,
    Area                  nvarchar(200)  NULL,
    Priority              nvarchar(30)   NULL,
    Activations           int            NULL,
    PeriodStart           date           NULL,
    PeriodEnd             date           NULL,
    Finding               nvarchar(1000) NULL,
    Classification        nvarchar(60)   NULL,
    ChangeRoute           nvarchar(60)   NULL,
    ActionType            nvarchar(60)   NULL,
    ActionText            nvarchar(2000) NULL,
    OwnerRole             nvarchar(80)   NULL,
    Owner                 nvarchar(256)  NULL,
    Cycle                 nvarchar(40)   NULL,
    DueDate               date           NULL,
    WRNo                  nvarchar(50)   NULL,
    ACRNo                 nvarchar(50)   NULL,
    MOCNo                 nvarchar(50)   NULL,
    MADBUpdated           bit            NULL CONSTRAINT DF_ICAR_Alarm_Record_MADB DEFAULT (0),
    VerificationCriterion nvarchar(1000) NULL,
    VerificationResult    nvarchar(2000) NULL,
    Reason                nvarchar(1000) NULL,
    MeetingRef            nvarchar(200)  NULL,
    Comments              nvarchar(2000) NULL,
    PreviousID            int            NULL,
    Source                nvarchar(20)   NULL CONSTRAINT DF_ICAR_Alarm_Record_Source DEFAULT ('Manual'),
    OpenedOn              datetime       NULL,
    ImplementedOn         datetime       NULL,
    VerifiedOn            datetime       NULL,
    ClosedOn              datetime       NULL,
    StatusChangedOn       datetime       NULL,
    CreatedOn             datetime       NULL CONSTRAINT DF_ICAR_Alarm_Record_CreatedOn DEFAULT (GETDATE()),
    CreatedBy             nvarchar(256)  NULL,
    ModifiedOn            datetime       NULL,
    ModifiedBy            nvarchar(256)  NULL);
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'UX_ICAR_Alarm_Record_IcarNo')
    CREATE UNIQUE INDEX UX_ICAR_Alarm_Record_IcarNo ON dbo.ICAR_Alarm_Record (IcarNo) WHERE IcarNo IS NOT NULL;
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_ICAR_Alarm_Record_Alarm')
    CREATE INDEX IX_ICAR_Alarm_Record_Alarm ON dbo.ICAR_Alarm_Record (Site, PITag, AlarmCondition) INCLUDE (Status);

IF OBJECT_ID('dbo.ICAR_Alarm_Event','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_Event (
    ID         bigint IDENTITY(1,1) NOT NULL CONSTRAINT PK_ICAR_Alarm_Event PRIMARY KEY,
    RecordID   int            NOT NULL,
    EventOn    datetime       NOT NULL CONSTRAINT DF_ICAR_Alarm_Event_On DEFAULT (GETDATE()),
    Actor      nvarchar(256)  NULL,
    EventType  nvarchar(40)   NOT NULL,   -- Created, Status, Owner, Due date, Classification, Edit after close
    FromValue  nvarchar(400)  NULL,
    ToValue    nvarchar(400)  NULL,
    Note       nvarchar(2000) NULL);
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_ICAR_Alarm_Event_Record')
    CREATE INDEX IX_ICAR_Alarm_Event_Record ON dbo.ICAR_Alarm_Event (RecordID, EventOn);

IF OBJECT_ID('dbo.ICAR_Alarm_Observation','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_Observation (
    ID             bigint IDENTITY(1,1) NOT NULL CONSTRAINT PK_ICAR_Alarm_Observation PRIMARY KEY,
    Site           nvarchar(20)   NOT NULL,
    PeriodEnd      date           NOT NULL,
    PITag          nvarchar(256)  NOT NULL,
    AlarmCondition nvarchar(100)  NOT NULL,
    Description    nvarchar(512)  NULL,
    AreaGroup      nvarchar(60)   NULL,
    Area           nvarchar(200)  NULL,
    Priority       nvarchar(30)   NULL,
    Activations    int            NOT NULL,
    ChatterEvents  int            NOT NULL,
    FleetingCount  int            NOT NULL,
    StandingHours  int            NULL,
    RankNo         int            NOT NULL,
    Finding        nvarchar(1000) NULL,
    SuggestedClass nvarchar(60)   NULL,
    RecordedOn     datetime       NOT NULL CONSTRAINT DF_ICAR_Alarm_Observation_On DEFAULT (GETDATE()),
    CONSTRAINT UQ_ICAR_Alarm_Observation UNIQUE (Site, PeriodEnd, PITag, AlarmCondition));

IF OBJECT_ID('dbo.ICAR_Alarm_Verification','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_Verification (
    ID             int IDENTITY(1,1) NOT NULL CONSTRAINT PK_ICAR_Alarm_Verification PRIMARY KEY,
    RecordID       int            NOT NULL,
    PeriodEnd      date           NOT NULL,
    MeetsCriterion bit            NOT NULL,
    Evidence       nvarchar(1000) NULL,
    IsAuto         bit            NOT NULL CONSTRAINT DF_ICAR_Alarm_Verification_Auto DEFAULT (0),
    RecordedOn     datetime       NOT NULL CONSTRAINT DF_ICAR_Alarm_Verification_On DEFAULT (GETDATE()),
    RecordedBy     nvarchar(256)  NULL,
    CONSTRAINT UQ_ICAR_Alarm_Verification UNIQUE (RecordID, PeriodEnd));

IF OBJECT_ID('dbo.ICAR_Alarm_Notification','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_Notification (
    ID         bigint IDENTITY(1,1) NOT NULL CONSTRAINT PK_ICAR_Alarm_Notification PRIMARY KEY,
    EventKey   nvarchar(200)  NOT NULL CONSTRAINT UQ_ICAR_Alarm_Notification UNIQUE,
    Code       nvarchar(5)    NOT NULL,
    Site       nvarchar(20)   NULL,
    RecordID   int            NULL,
    Recipients nvarchar(2000) NULL,
    Cc         nvarchar(2000) NULL,
    Subject    nvarchar(400)  NOT NULL,
    Body       nvarchar(max)  NOT NULL,
    QueuedOn   datetime       NOT NULL CONSTRAINT DF_ICAR_Alarm_Notification_On DEFAULT (GETDATE()),
    SentOn     datetime       NULL,
    Attempts   int            NOT NULL CONSTRAINT DF_ICAR_Alarm_Notification_Att DEFAULT (0),
    LastError  nvarchar(2000) NULL,
    CancelledOn datetime      NULL);

IF OBJECT_ID('dbo.ICAR_Alarm_Run','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_Run (
    ID            int IDENTITY(1,1) NOT NULL CONSTRAINT PK_ICAR_Alarm_Run PRIMARY KEY,
    Site          nvarchar(20)   NULL,          -- NULL = every enabled site
    RunType       nvarchar(20)   NOT NULL CONSTRAINT DF_ICAR_Alarm_Run_Type DEFAULT ('Weekly'),   -- Weekly | Daily
    PeriodEnd     date           NULL,          -- weekly window = the 7 days before this date (default: today)
    Status        nvarchar(20)   NULL,
    DraftsCreated int            NULL,
    Observations  int            NULL,
    Verifications int            NULL,
    Notifications int            NULL,
    Message       nvarchar(2000) NULL,
    StartedOn     datetime       NULL,
    FinishedOn    datetime       NULL,
    CreatedOn     datetime       NOT NULL CONSTRAINT DF_ICAR_Alarm_Run_CreatedOn DEFAULT (GETDATE()),
    CreatedBy     nvarchar(256)  NULL);

/* v4: owner response (accept / reject) on the ICAR */
IF COL_LENGTH('dbo.ICAR_Alarm_Record', 'OwnerResponse') IS NULL ALTER TABLE dbo.ICAR_Alarm_Record ADD OwnerResponse nvarchar(20) NULL;
IF COL_LENGTH('dbo.ICAR_Alarm_Record', 'OwnerResponseOn') IS NULL ALTER TABLE dbo.ICAR_Alarm_Record ADD OwnerResponseOn datetime NULL;
IF COL_LENGTH('dbo.ICAR_Alarm_Record', 'OwnerComment') IS NULL ALTER TABLE dbo.ICAR_Alarm_Record ADD OwnerComment nvarchar(1000) NULL;
IF COL_LENGTH('dbo.ICAR_Alarm_Notification', 'ToUser') IS NULL ALTER TABLE dbo.ICAR_Alarm_Notification ADD ToUser nvarchar(256) NULL;
IF COL_LENGTH('dbo.ICAR_Alarm_Notification', 'Link') IS NULL ALTER TABLE dbo.ICAR_Alarm_Notification ADD Link nvarchar(1000) NULL;

/* v4: stage action log - what was done at each stage (status at the time is stamped automatically) */
IF OBJECT_ID('dbo.ICAR_Alarm_Note','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_Note (
    ID        int IDENTITY(1,1) NOT NULL CONSTRAINT PK_ICAR_Alarm_Note PRIMARY KEY,
    RecordID  int            NOT NULL,
    ActionID  int            NULL,
    NoteType  nvarchar(30)   NOT NULL CONSTRAINT DF_ICAR_Alarm_Note_Type DEFAULT (N'Progress update'),
    Note      nvarchar(2000) NOT NULL,
    CreatedOn datetime       NULL CONSTRAINT DF_ICAR_Alarm_Note_CreatedOn DEFAULT (GETDATE()),
    CreatedBy nvarchar(256)  NULL);
IF COL_LENGTH('dbo.ICAR_Alarm_Note', 'Stage') IS NULL ALTER TABLE dbo.ICAR_Alarm_Note ADD Stage nvarchar(30) NULL;
IF COL_LENGTH('dbo.ICAR_Alarm_Note', 'Reference') IS NULL ALTER TABLE dbo.ICAR_Alarm_Note ADD Reference nvarchar(100) NULL;
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'IX_ICAR_Alarm_Note_Record')
    CREATE INDEX IX_ICAR_Alarm_Note_Record ON dbo.ICAR_Alarm_Note (RecordID, CreatedOn);
GO

/* ---------- 2. Seed data (only rows that are missing) ---------- */
INSERT dbo.ICAR_Alarm_Config (Name, Value, Description)
SELECT s.Name, s.Value, s.Description FROM (VALUES
 (N'EnforceRoles',           N'0',  N'1 = only the roles in ICAR_Alarm_Transition may change a status (map users in ICAR_Alarm_UserRole first). 0 = anyone with edit rights on the page.'),
 (N'OwnerMustBeRegistered',  N'0',  N'1 = the Owner must be a user in ICAR_Alarm_UserRole.'),
 (N'RequireWeeklyEvidence',  N'1',  N'1 = Verified needs the classification''s RequiredWeeks qualifying weekly reports after Implemented (auto-checked by the weekly run, or entered by hand).'),
 (N'DraftTopN',              N'10', N'Weekly run: the top-N alarms by activations are bad-actor candidates (top-10 = D2).'),
 (N'MaxDraftsPerRun',        N'10', N'Weekly run: at most this many new Draft ICARs per site per run.'),
 (N'ChatterSeconds',         N'60', N'Chattering = 3 activations within this many seconds.'),
 (N'FleetingSeconds',        N'10', N'Fleeting = returns to normal within this many seconds.'),
 (N'FleetingPct',            N'50', N'Fleeting finding when at least this % of activations are fleeting.'),
 (N'FleetingMinActivations', N'10', N'... and the alarm has at least this many activations in the week.'),
 (N'StandingHours',          N'24', N'Standing / stale = still active this many hours before the end of the period.'),
 (N'FaultConditions',        N'IOP,IOP-,CNF,OOP', N'Alarm conditions treated as instrument faults.'),
 (N'LookbackDays',           N'7',  N'Weekly run reads this many extra days before the period to find standing alarms.'),
 (N'ReminderDays',           N'3',  N'N2 reminder this many days before the due date.'),
 (N'EscalationDays',         N'7',  N'N4 escalation when overdue by more than this many days.'),
 (N'PortalUrl',              N'',   N'Link put in e-mails, e.g. https://server/AssetIntellect/portal/dashboard?elementPath=...'),
 (N'NotificationsEnabled',   N'0',  N'1 = send queued e-mails through Database Mail (ICAR_Alarm_SendMail).'),
 (N'DbMailProfile',          N'',   N'Database Mail profile used to send ICAR e-mails.'),
 (N'OwnerPageUrl',           N'',   N'Link to the ICAR Owner page put in the owner e-mails (N1, N2, N3, N6), e.g. https://server/AssetIntellect/portal/dashboard?elementPath=...&tabId=...'),
 (N'DraftsPageUrl',          N'',   N'Link to the ICAR Drafts page put in the Champion / ART e-mails (N0, owner rejected).'),
 (N'OpenTasksPageUrl',       N'',   N'Link to the ICAR Open Tasks page put in the escalation / verification e-mails (N4, N5).'),
 (N'EmailDomains',           N'MAADEN=maaden.com.sa;DIMENSIONSOFT=dimensionsoft.com', N'DOMAIN=mail domain pairs. An e-mail address is taken from ICAR users, then from the AI user list, else built as <login>@<domain> (MAADEN\MurjanM -> MurjanM@maaden.com.sa).'),
 (N'EmailDefaultDomain',     N'maaden.com.sa', N'Mail domain for logins whose AD domain is not in EmailDomains.'),
 (N'MailSender',             N'Scheduler', N'Scheduler = the AI scheduling engine tasks send the queue (script Send-IcarNotification.ps1); DatabaseMail = ICAR_Alarm_SendMail (needs NotificationsEnabled = 1 and DbMailProfile).'),
 (N'RequireMadbIdOnOpen',    N'1',  N'1 = MADB ID is mandatory before an ICAR can be opened (tab 6: MADB ID mandatory).'),
 (N'DraftsTopOnly',          N'1',  N'1 = the weekly run creates Draft ICARs only for the week''s top-N bad actors (DraftTopN).')
) s(Name, Value, Description)
WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Config c WHERE c.Name = s.Name);

INSERT dbo.ICAR_Alarm_Status (Status, Ordering, Meaning, IsFinal, IsOutstanding, IsCommitted, OverdueEligible, Colour, Notification)
SELECT s.* FROM (VALUES
 (N'Draft',        1, N'Created by the weekly run or by hand; not yet reviewed by the ART',                       0, 1, 0, 0, N'#9AA5AE', NULL),
 (N'Open',         2, N'Action assigned to a named owner with a due date',                                        0, 1, 1, 1, N'#5E8FB5', N'N1'),
 (N'In progress',  3, N'Owner working; work request or ACR raised',                                               0, 1, 1, 1, N'#1E4D72', NULL),
 (N'Awaiting MOC', 4, N'ACR submitted; waiting for MOC approval / implementation',                                0, 1, 1, 1, N'#8C6BB1', NULL),
 (N'Implemented',  5, N'Change or repair done; MADB updated where applicable; verification due',                  0, 1, 1, 0, N'#D9822B', N'N5'),
 (N'Verified',     6, N'Verification criterion met on the weekly report(s)',                                      0, 1, 1, 0, N'#3A8FA3', NULL),
 (N'Closed',       7, N'Action complete with evidence (reopen = new ICAR linked to this one)',                    1, 0, 1, 0, N'#2E7D5B', N'N6'),
 (N'Cancelled',    8, N'No longer needed (e.g. equipment removed); reason mandatory',                             1, 0, 0, 0, N'#A7AFB8', NULL),
 (N'Rejected',     9, N'ART decided no action is needed; reason mandatory',                                       1, 0, 0, 0, N'#6E3F17', NULL)
) s(Status, Ordering, Meaning, IsFinal, IsOutstanding, IsCommitted, OverdueEligible, Colour, Notification)
WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Status t WHERE t.Status = s.Status);

INSERT dbo.ICAR_Alarm_Transition (FromStatus, ToStatus, Roles)
SELECT s.* FROM (VALUES
 (N'Draft',        N'Open',         N'Champion'),
 (N'Draft',        N'Rejected',     N'Champion,ART'),
 (N'Open',         N'In progress',  N'Owner,Champion'),
 (N'Open',         N'Cancelled',    N'Champion'),
 (N'In progress',  N'Awaiting MOC', N'Owner,Champion'),
 (N'In progress',  N'Implemented',  N'Owner,Champion'),
 (N'Awaiting MOC', N'Implemented',  N'Owner,Champion'),
 (N'Awaiting MOC', N'In progress',  N'Owner,Champion'),
 (N'Implemented',  N'Verified',     N'Champion'),
 (N'Implemented',  N'In progress',  N'Owner,Champion'),
 (N'Verified',     N'Closed',       N'Champion'),
 (N'Verified',     N'In progress',  N'Champion')
) s(FromStatus, ToStatus, Roles)
WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Transition t WHERE t.FromStatus = s.FromStatus AND t.ToStatus = s.ToStatus);

/* v4: the owner can reject an Open ICAR - it goes back to the Drafts page (Draft, owner response Rejected, reason mandatory) */
INSERT dbo.ICAR_Alarm_Transition (FromStatus, ToStatus, Roles)
SELECT N'Open', N'Draft', N'Owner,Champion' WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Transition WHERE FromStatus = N'Open' AND ToStatus = N'Draft');
/* v4: the workflow document has no approval step - drop the v3 'Awaiting approval' status if present */
IF EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Status WHERE Status = N'Awaiting approval')
BEGIN
    ALTER TABLE dbo.ICAR_Alarm_Record DISABLE TRIGGER ALL;
    UPDATE dbo.ICAR_Alarm_Record SET Status = N'Draft' WHERE Status = N'Awaiting approval';
    ALTER TABLE dbo.ICAR_Alarm_Record ENABLE TRIGGER ALL;
    DELETE dbo.ICAR_Alarm_Transition WHERE FromStatus = N'Awaiting approval' OR ToStatus = N'Awaiting approval';
    DELETE dbo.ICAR_Alarm_Status WHERE Status = N'Awaiting approval';
END
INSERT dbo.ICAR_Alarm_Transition (FromStatus, ToStatus, Roles)
SELECT N'Draft', N'Open', N'Champion' WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Transition WHERE FromStatus = N'Draft' AND ToStatus = N'Open');
UPDATE st SET Ordering = v.o FROM dbo.ICAR_Alarm_Status st JOIN (VALUES (N'Draft',1),(N'Open',2),(N'In progress',3),(N'Awaiting MOC',4),
    (N'Implemented',5),(N'Verified',6),(N'Closed',7),(N'Cancelled',8),(N'Rejected',9)) v(s, o) ON v.s = st.Status WHERE st.Ordering <> v.o;
UPDATE dbo.ICAR_Alarm_Status SET Meaning = N'Created by the weekly run or manually; not yet reviewed (or rejected by the owner and waiting to be re-assigned)' WHERE Status = N'Draft';
/* v4: one ICAR = one action; the status is set directly (v2 action roll-up off) */
UPDATE dbo.ICAR_Alarm_Config SET Value = N'0' WHERE Name = N'AutoIssueStatus';

INSERT dbo.ICAR_Alarm_Classification (Classification, Finding, ChangeRoute, ActionType, OwnerRole, DueDays, ClosurePoint, Verification, RequiredWeeks, CreatesIcar, AutoPrecedence, Ordering)
SELECT s.* FROM (VALUES
 (N'Instrument fault',          N'IOP / IOP- / CNF / OOP condition',                               N'Maintenance work order (E&I)',      N'Work request',        N'Action owner - E&I Maintenance',      14, N'Work order completed',                                             N'No IOP / fault alarm for 2 weeks after repair',                                     2, 1, 1, 1),
 (N'Nuisance - chattering',     N'Chattering (>= 3 activations in 60 s)',                          N'MOC - alarm setting change',        N'ACR via MOC',         N'Action owner - Process / DCS team',   30, N'MOC implemented and MADB updated',                                  N'Alarm absent from the weekly bad-actor / chattering list for 2 consecutive weeks', 2, 1, 2, 2),
 (N'Nuisance - fleeting',       N'Fleeting (< 10 s), >= 50% of activations',                       N'MOC - alarm setting change',        N'ACR via MOC',         N'Action owner - Process / DCS team',   30, N'MOC implemented and MADB updated',                                  N'Fleeting count reduced on the weekly report',                                      1, 1, 3, 3),
 (N'Setpoint discrepancy',      N'DCS setpoint differs from the as-built index (> 0.1%), or high limit >= range max', N'MOC - alarm setting change', N'ACR via MOC', N'Action owner - Process / DCS team', 30, N'Correct value confirmed; DCS or index corrected; MADB updated', N'TP file / MADB shows one agreed setpoint',                                          0, 1, NULL, 4),
 (N'Bad actor',                 N'Top-10 by activations, no other finding',                        N'MOC - alarm setting change',        N'ACR via MOC',         N'Action owner - Operations',           30, N'MOC implemented, or justification accepted by the ART',             N'Alarm leaves the top-10 list',                                                     1, 1, 6, 5),
 (N'Standing / stale',          N'Open >= 24 h at end of period',                                  N'Operations review',                 N'Operations review',   N'Action owner - Operations',           14, N'Cause corrected or ACR raised',                                     N'Alarm returns to normal / no longer standing',                                     1, 1, 4, 6),
 (N'Data / configuration gap',  N'Full tag or priority ambiguous / not in CAMS',                   N'Data correction (no plant change)', N'Data correction',     N'Action owner - Digitalization / DCS', 7,  N'Full tag and priority resolved in Alarm Sentinel reference data',   N'Priority shown (not Ambiguous) in Alarm Sentinel',                                 0, 1, 5, 7),
 (N'Logging (not annunciated)', N'Logging priority',                                               N'None - monitor',                    N'No ICAR',             NULL,                                   NULL, NULL, NULL, 0, 0, NULL, 8),
 (N'No finding - monitor',      N'None',                                                           N'None - monitor',                    N'No ICAR',             NULL,                                   NULL, NULL, NULL, 0, 0, NULL, 9)
) s(Classification, Finding, ChangeRoute, ActionType, OwnerRole, DueDays, ClosurePoint, Verification, RequiredWeeks, CreatesIcar, AutoPrecedence, Ordering)
WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Classification t WHERE t.Classification = s.Classification);

INSERT dbo.ICAR_Alarm_PickList (ListName, Value, Ordering)
SELECT s.* FROM (VALUES
 (N'ChangeRoute', N'MOC - alarm setting change', 1), (N'ChangeRoute', N'Maintenance work order (E&I)', 2),
 (N'ChangeRoute', N'Operations review', 3), (N'ChangeRoute', N'Data correction (no plant change)', 4), (N'ChangeRoute', N'None - monitor', 5),
 (N'ActionType', N'ACR via MOC', 1), (N'ActionType', N'Work request', 2), (N'ActionType', N'Dynamic suppression', 3),
 (N'ActionType', N'Justify', 4), (N'ActionType', N'Data correction', 5), (N'ActionType', N'Operations review', 6),
 (N'OwnerRole', N'Action owner - Process / DCS team', 1), (N'OwnerRole', N'Action owner - E&I Maintenance', 2),
 (N'OwnerRole', N'Action owner - Operations', 3), (N'OwnerRole', N'Action owner - Digitalization / DCS', 4),
 (N'Cycle', N'Weekly cycle 1 (top-10)', 1), (N'Cycle', N'Weekly cycle 2', 2), (N'Cycle', N'Backlog', 3),
 (N'Priority', N'High', 1), (N'Priority', N'Medium', 2), (N'Priority', N'Low', 3), (N'Priority', N'Logging', 4),
 (N'Priority', N'Ambiguous', 5), (N'Priority', N'Unresolved', 6),
 (N'Condition', N'HI', 1), (N'Condition', N'HH', 2), (N'Condition', N'LO', 3), (N'Condition', N'LL', 4), (N'Condition', N'ALM', 5),
 (N'Condition', N'IOP', 6), (N'Condition', N'IOP-', 7), (N'Condition', N'CNF', 8), (N'Condition', N'OOP', 9),
 (N'NoteType', N'Accepted', 1), (N'NoteType', N'Progress update', 2), (N'NoteType', N'Work request raised', 3), (N'NoteType', N'ACR submitted', 4),
 (N'NoteType', N'MOC approved', 5), (N'NoteType', N'Change implemented', 6), (N'NoteType', N'MADB updated', 7), (N'NoteType', N'Evidence', 8),
 (N'NoteType', N'Question', 9), (N'NoteType', N'Comment', 10)
) s(ListName, Value, Ordering)
WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_PickList t WHERE t.ListName = s.ListName AND t.Value = s.Value);

INSERT dbo.ICAR_Alarm_Site (Site, PlantName, NumberPrefix, SourceSynonym, AreaMatch, Enabled, Ordering)
SELECT s.* FROM (VALUES
 (N'AMP3', N'AMP-III', N'ICAR-AMP3', N'ICAR_Alarm_Src_AMP3', N'Left5',    1, 1),
 (N'PAP',  N'PAP',     N'ICAR-PAP',  N'ICAR_Alarm_Src_PAP',  N'Contains', 1, 2)
) s(Site, PlantName, NumberPrefix, SourceSynonym, AreaMatch, Enabled, Ordering)
WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Site t WHERE t.Site = s.Site);

INSERT dbo.ICAR_Alarm_AreaMap (Site, Code, AreaGroup, Area)
SELECT s.* FROM (VALUES
 (N'AMP3', N'27C10', N'Process', N'Reformer (27C10)'),
 (N'AMP3', N'27C30', N'Process', N'CO Removal (27C30)'),
 (N'AMP3', N'27C50', N'Process', N'Ammonia Loops (27C50)'),
 (N'AMP3', N'27C60', N'Process', N'Refrigeration (27C60)'),
 (N'AMP3', N'27C70', N'Process', N'ARU/HRU (27C70)'),
 (N'AMP3', N'27C80', N'Process', N'BFW (27C80)'),
 (N'AMP3', N'27C90', N'Process', N'Flare (27C90)'),
 (N'AMP3', N'27000', N'Utility', N'27000 Main Control Building (DCS / ESD)'),
 (N'AMP3', N'27100', N'Utility', N'27100 OSBL Substation (DCS / ESD)'),
 (N'AMP3', N'27110', N'Utility', N'27110 Demineralization Unit and Water Tanks'),
 (N'AMP3', N'27120', N'Utility', N'27120 Start-up boiler and STG'),
 (N'AMP3', N'27130', N'Utility', N'27130 Nitrogen System'),
 (N'AMP3', N'27140', N'Utility', N'27140 Closed Loop Cooling Water System'),
 (N'AMP3', N'27150', N'Utility', N'27150'),
 (N'AMP3', N'27210', N'Utility', N'27210 Ammonia Storage and Handling System'),
 (N'AMP3', N'27220', N'Utility', N'27220'),
 (N'AMP3', N'27900', N'Utility', N'27900'),
 (N'AMP3', N'279AC', N'Utility', N'279AC Air Compressor System'),
 (N'AMP3', N'279EA', N'Utility', N'279EA Storm Water Collection'),
 (N'AMP3', N'279EE', N'Utility', N'279EE Sewage Collection'),
 (N'AMP3', N'279FF', N'Utility', N'279FF NG intake'),
 (N'AMP3', N'279FS', N'Utility', N'279FS'),
 (N'AMP3', N'279LA', N'Utility', N'279LA'),
 (N'AMP3', N'279PF', N'Utility', N'279PF'),
 (N'AMP3', N'279PG', N'Utility', N'279PG'),
 (N'AMP3', N'279PH', N'Utility', N'279PH'),
 (N'AMP3', N'279PJ', N'Utility', N'279PJ'),
 (N'AMP3', N'279WJ', N'Utility', N'279WJ'),
 (N'AMP3', N'27C00', N'Common', N'27C00 Ammonia Plant - Common'),
 (N'AMP3', N'27CFF', N'Common', N'27CFF'),
 (N'AMP3', N'27CPD', N'Common', N'27CPD'),
 (N'AMP3', N'27SCA', N'Common', N'27SCA'),
 (N'PAP', N'3A40', N'Train A', N'28% Acid Clarification and Storage (3A40)'),
 (N'PAP', N'3A30', N'Train A', N'28% Acid Distribution and Sump (3A30)'),
 (N'PAP', N'3A60', N'Train A', N'54% Acid Clarification and Storage (3A60)'),
 (N'PAP', N'3A50', N'Train A', N'Concentration Distribution, Sump and FSA Collection Tank (3A50)'),
 (N'PAP', N'3A5A', N'Train A', N'Concentration with FSA Recovery Subunit A (3A5A)'),
 (N'PAP', N'3A5B', N'Train A', N'Concentration with FSA Recovery Subunit B (3A5B)'),
 (N'PAP', N'3A5C', N'Train A', N'Concentration with FSA Recovery Subunit C (3A5C)'),
 (N'PAP', N'3A5D', N'Train A', N'Concentration with FSA Recovery Subunit D (3A5D)'),
 (N'PAP', N'3A3A', N'Train A', N'Filtration - Tilting Pan Filter Subunit A (3A3A)'),
 (N'PAP', N'3A3B', N'Train A', N'Filtration - Tilting Pan Filter Subunit B (3A3B)'),
 (N'PAP', N'3A10', N'Train A', N'Fume Scrubber (3A10)'),
 (N'PAP', N'3A70', N'Train A', N'Hot Well and Cooling Tower Heat Exchangers (3A70)'),
 (N'PAP', N'3A20', N'Train A', N'Reaction Area - Reactor (3A20)'),
 (N'PAP', N'3A90', N'Train A', N'Vacuum Pump Seal Water Reuse (3A90)'),
 (N'PAP', N'3A80', N'Train A', N'Wash Water System (3A80)'),
 (N'PAP', N'3B40', N'Train B', N'28% Acid Clarification and Storage (3B40)'),
 (N'PAP', N'3B30', N'Train B', N'28% Acid Distribution and Sump (3B30)'),
 (N'PAP', N'3B60', N'Train B', N'54% Acid Clarification and Storage (3B60)'),
 (N'PAP', N'3B50', N'Train B', N'Concentration Distribution and Sump (3B50)'),
 (N'PAP', N'3B5A', N'Train B', N'Concentration with FSA Recovery Subunit A (3B5A)'),
 (N'PAP', N'3B5B', N'Train B', N'Concentration with FSA Recovery Subunit B (3B5B)'),
 (N'PAP', N'3B5C', N'Train B', N'Concentration with FSA Recovery Subunit C (3B5C)'),
 (N'PAP', N'3B5D', N'Train B', N'Concentration with FSA Recovery Subunit D (3B5D)'),
 (N'PAP', N'3B3A', N'Train B', N'Filtration - Tilting Pan Filter Subunit A (3B3A)'),
 (N'PAP', N'3B3B', N'Train B', N'Filtration - Tilting Pan Filter Subunit B (3B3B)'),
 (N'PAP', N'3B10', N'Train B', N'Fume Scrubber (3B10)'),
 (N'PAP', N'3B70', N'Train B', N'Hot Well and Cooling Tower Heat Exchangers (3B70)'),
 (N'PAP', N'3B20', N'Train B', N'Reaction Area - Reactor (3B20)'),
 (N'PAP', N'3B90', N'Train B', N'Vacuum Pump Seal Water Reuse (3B90)'),
 (N'PAP', N'3B80', N'Train B', N'Wash Water System (3B80)'),
 (N'PAP', N'3C40', N'Train C', N'28% Acid Clarification and Storage (3C40)'),
 (N'PAP', N'3C30', N'Train C', N'28% Acid Distribution and Sump (3C30)'),
 (N'PAP', N'3C60', N'Train C', N'54% Acid Clarification and Storage (3C60)'),
 (N'PAP', N'3C50', N'Train C', N'Concentration Distribution and Sump (3C50)'),
 (N'PAP', N'3C5A', N'Train C', N'Concentration with FSA Recovery Subunit A (3C5A)'),
 (N'PAP', N'3C5B', N'Train C', N'Concentration with FSA Recovery Subunit B (3C5B)'),
 (N'PAP', N'3C5C', N'Train C', N'Concentration with FSA Recovery Subunit C (3C5C)'),
 (N'PAP', N'3C5D', N'Train C', N'Concentration with FSA Recovery Subunit D (3C5D)'),
 (N'PAP', N'3C3A', N'Train C', N'Filtration - Tilting Pan Filter Subunit A (3C3A)'),
 (N'PAP', N'3C3B', N'Train C', N'Filtration - Tilting Pan Filter Subunit B (3C3B)'),
 (N'PAP', N'3C10', N'Train C', N'Fume Scrubber (3C10)'),
 (N'PAP', N'3C70', N'Train C', N'Hot Well and Cooling Tower Heat Exchangers (3C70)'),
 (N'PAP', N'3C20', N'Train C', N'Reaction Area - Reactor (3C20)'),
 (N'PAP', N'3C90', N'Train C', N'Vacuum Pump Seal Water Reuse (3C90)'),
 (N'PAP', N'3C80', N'Train C', N'Wash Water System (3C80)'),
 (N'PAP', N'07ZZ', N'Common', N'07ZZ'),
 (N'PAP', N'09AA', N'Common', N'09AA'),
 (N'PAP', N'09EA', N'Common', N'09EA'),
 (N'PAP', N'09WF', N'Common', N'09WF'),
 (N'PAP', N'09WG', N'Common', N'09WG'),
 (N'PAP', N'09WL', N'Common', N'09WL'),
 (N'PAP', N'09WR', N'Common', N'09WR'),
 (N'PAP', N'09YF', N'Common', N'09YF'),
 (N'PAP', N'1A11', N'Common', N'1A11'),
 (N'PAP', N'1A61', N'Common', N'1A61'),
 (N'PAP', N'2A22', N'Common', N'2A22'),
 (N'PAP', N'2B22', N'Common', N'2B22'),
 (N'PAP', N'2C22', N'Common', N'2C22'),
 (N'PAP', N'3AEV', N'Common', N'3AEV'),
 (N'PAP', N'3FGS', N'Common', N'3FGS'),
 (N'PAP', N'72D0', N'Common', N'72D0'),
 (N'PAP', N'72V0', N'Common', N'72V0'),
 (N'PAP', N'8NY0', N'Common', N'8NY0'),
 (N'PAP', N'8P00', N'Common', N'8P00'),
 (N'PAP', N'3000', N'Common', N'General (3000)'),
 (N'PAP', N'30DD', N'Common', N'Plant MAC DCS : Control Building (30DD)'),
 (N'PAP', N'3130', N'Raw Material', N'Defoamer (3130)'),
 (N'PAP', N'3120', N'Raw Material', N'Diatomaceous Earth (DE) (3120)'),
 (N'PAP', N'3115', N'Raw Material', N'Kaolin (3115)'),
 (N'PAP', N'3110', N'Raw Material', N'Rock Slurry (3110)'),
 (N'PAP', N'3210', N'Cooling Tower', N'Process Water Cooling Tower (3210)'),
 (N'PAP', N'3420', N'Concentrate', N'Condensate Collection System (3420)'),
 (N'PAP', N'39MA', N'Utilities', N'Pipe Racks : Utilities Mainly Located on Pipe Racks (39MA)'),
 (N'PAP', N'39WG', N'Utilities', N'Water : Potable Water Distribution (39WG)'),
 (N'PAP', N'3JDD', N'Control Building 1', N'Plant MAC DCS : West Substation (3JDD)'),
 (N'PAP', N'3KDD', N'Control Building 2', N'Plant MAC DCS : East Substtation (3KDD)')
) s(Site, Code, AreaGroup, Area)
WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_AreaMap t WHERE t.Site = s.Site AND t.Code = s.Code);
GO

/* ---------- 3. Alarm data sources (synonyms) ---------- */
/* alarm tables of the Alarm Sentinel database (same SQL Server) */
IF OBJECT_ID(N'[__ALARM_DB__].dbo.[_MaadenAMP3_DCS_ProcessAlarmsAMP3_2]') IS NULL THROW 51050, N'AMP3 alarm table [__ALARM_DB__].dbo.[_MaadenAMP3_DCS_ProcessAlarmsAMP3_2] not found (check $alarmDb at the top of the script).', 1;
IF OBJECT_ID(N'[__ALARM_DB__].dbo.[_Maaden_DCS_ProcessAlarms_1]') IS NULL THROW 51051, N'PAP alarm table [__ALARM_DB__].dbo.[_Maaden_DCS_ProcessAlarms_1] not found (check $alarmDb at the top of the script).', 1;
IF OBJECT_ID('dbo.ICAR_Alarm_Src_AMP3','SN') IS NOT NULL DROP SYNONYM dbo.ICAR_Alarm_Src_AMP3;
CREATE SYNONYM dbo.ICAR_Alarm_Src_AMP3 FOR [__ALARM_DB__].dbo.[_MaadenAMP3_DCS_ProcessAlarmsAMP3_2];
IF OBJECT_ID('dbo.ICAR_Alarm_Src_PAP','SN') IS NOT NULL DROP SYNONYM dbo.ICAR_Alarm_Src_PAP;
CREATE SYNONYM dbo.ICAR_Alarm_Src_PAP FOR [__ALARM_DB__].dbo.[_Maaden_DCS_ProcessAlarms_1];
/* Asset Intellect user list (owner dropdown, e-mail addresses) - the ICAR tables live in the AI portal database itself */
IF OBJECT_ID(N'dbo.AI_UserList') IS NULL THROW 51052, N'dbo.AI_UserList not found - run this script in the Asset Intellect portal database (AIPortal).', 1;
IF OBJECT_ID('dbo.ICAR_Alarm_AIUserList','SN') IS NOT NULL DROP SYNONYM dbo.ICAR_Alarm_AIUserList;
CREATE SYNONYM dbo.ICAR_Alarm_AIUserList FOR dbo.AI_UserList;
GO

/* ---------- owner directory: domain users for the owner drop-downs (filled by Invoke-IcarScheduler.ps1 -Mode SyncUsers / the daily task) ---------- */
SET NOCOUNT ON;
IF OBJECT_ID('dbo.ICAR_Alarm_Directory','U') IS NULL
CREATE TABLE dbo.ICAR_Alarm_Directory (
    UserName     nvarchar(256) NOT NULL CONSTRAINT PK_ICAR_Alarm_Directory PRIMARY KEY,   /* DOMAIN\login */
    LoginKey     AS LOWER(RIGHT(UserName, CHARINDEX(N'\', REVERSE(UserName) + N'\') - 1)) PERSISTED,
    DisplayName  nvarchar(256) NULL,
    EmailAddress nvarchar(256) NULL,
    Department   nvarchar(256) NULL,
    Enabled      bit           NOT NULL CONSTRAINT DF_ICAR_Alarm_Directory_Enabled DEFAULT (1),
    SyncedOn     datetime      NOT NULL CONSTRAINT DF_ICAR_Alarm_Directory_SyncedOn DEFAULT (GETDATE()));
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_ICAR_Alarm_Directory_LoginKey' AND object_id = OBJECT_ID('dbo.ICAR_Alarm_Directory'))
    CREATE INDEX IX_ICAR_Alarm_Directory_LoginKey ON dbo.ICAR_Alarm_Directory (LoginKey) INCLUDE (DisplayName, EmailAddress, Enabled);
INSERT dbo.ICAR_Alarm_Config (Name, Value, Description)
SELECT c.Name, c.Value, c.Description FROM (VALUES
 (N'DirectorySync',       N'1',      N'1 = the daily task copies the domain users into dbo.ICAR_Alarm_Directory (owner drop-downs). 0 = only Asset Intellect users.'),
 (N'DirectoryDomain',     N'MAADEN', N'NetBIOS domain put in front of the login (DOMAIN\login) for the directory users.'),
 (N'DirectorySearchRoot', N'',       N'Optional LDAP path to limit the users, e.g. OU=Users,DC=maaden,DC=com,DC=sa. Blank = the whole domain of the account that runs the sync.'),
 (N'DirectoryFilter',     N'(&(objectCategory=person)(objectClass=user)(mail=*)(givenName=*)(!(userAccountControl:1.2.840.113556.1.4.803:=2)))',
                                     N'LDAP filter for the owner list. Default = enabled people with an e-mail address. Add (memberOf=CN=...) to limit to one AD group.')
) c(Name, Value, Description)
WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Config x WHERE x.Name = c.Name);
GO

/* ---------- 4. Helper functions and views ---------- */
IF OBJECT_ID('dbo.ICAR_Alarm_Cfg','FN') IS NULL EXEC('CREATE FUNCTION dbo.ICAR_Alarm_Cfg(@Name nvarchar(100)) RETURNS nvarchar(1000) AS BEGIN RETURN NULL END');
GO

ALTER FUNCTION dbo.ICAR_Alarm_Cfg(@Name nvarchar(100)) RETURNS nvarchar(1000)
AS
BEGIN
    RETURN (SELECT Value FROM dbo.ICAR_Alarm_Config WHERE Name = @Name);
END;
GO

/* AI fills CreatedBy/ModifiedBy with the bare login (SinghS) while pickers may hold DOMAIN\SinghS: compare on the bare, lower-case name */
IF OBJECT_ID('dbo.ICAR_Alarm_UserKey','FN') IS NULL EXEC('CREATE FUNCTION dbo.ICAR_Alarm_UserKey(@u nvarchar(256)) RETURNS nvarchar(256) AS BEGIN RETURN NULL END');
GO

ALTER FUNCTION dbo.ICAR_Alarm_UserKey(@u nvarchar(256)) RETURNS nvarchar(256)
AS
BEGIN
    RETURN LOWER(LTRIM(RTRIM(RIGHT(@u, CHARINDEX(N'\', REVERSE(@u) + N'\') - 1))));
END;
GO

/* Site visibility: the sites a user's ICAR roles cover (all sites when the user has no site-limited role) */
IF OBJECT_ID('dbo.ICAR_Alarm_VisibleSites','IF') IS NULL EXEC('CREATE FUNCTION dbo.ICAR_Alarm_VisibleSites(@User nvarchar(256)) RETURNS TABLE AS RETURN SELECT CAST(NULL AS nvarchar(20)) AS Site');
GO

ALTER FUNCTION dbo.ICAR_Alarm_VisibleSites(@User nvarchar(256)) RETURNS TABLE
AS RETURN
SELECT s.Site FROM dbo.ICAR_Alarm_Site s
WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_UserRole u WHERE u.Enabled = 1 AND u.Site IS NOT NULL AND dbo.ICAR_Alarm_UserKey(u.Username) = dbo.ICAR_Alarm_UserKey(@User))
   OR EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_UserRole u WHERE u.Enabled = 1 AND dbo.ICAR_Alarm_UserKey(u.Username) = dbo.ICAR_Alarm_UserKey(@User) AND (u.Site IS NULL OR u.Site = s.Site));
GO

/* Asset Intellect users (owner dropdown): the AI user list (synonym ICAR_Alarm_AIUserList -> AI_UserList) */
IF OBJECT_ID('dbo.ICAR_Alarm_Owner_V','V') IS NULL EXEC('CREATE VIEW dbo.ICAR_Alarm_Owner_V AS SELECT 1 AS x');
GO

ALTER VIEW dbo.ICAR_Alarm_Owner_V
AS
/* Owner drop-downs: every active Asset Intellect user, plus every enabled domain user from the directory sync
   that is not already an Asset Intellect user. */
SELECT u.UserName, NULLIF(LTRIM(u.DisplayName), N'') AS DisplayName, NULLIF(LTRIM(u.EmailAddress), N'') AS EmailAddress,
       ISNULL(NULLIF(LTRIM(u.DisplayName), N''), u.UserName) + N'  (' + u.UserName + N')' AS Label
FROM dbo.ICAR_Alarm_AIUserList u
WHERE ISNULL(u.IsDeactivated, 0) = 0 AND NULLIF(LTRIM(u.UserName), N'') IS NOT NULL
UNION ALL
SELECT d.UserName, d.DisplayName, d.EmailAddress,
       ISNULL(d.DisplayName, d.UserName) + N'  (' + d.UserName + N')' AS Label
FROM dbo.ICAR_Alarm_Directory d
WHERE d.Enabled = 1
  AND NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_AIUserList a
                  WHERE LOWER(LTRIM(RTRIM(RIGHT(a.UserName, CHARINDEX(N'\', REVERSE(a.UserName) + N'\') - 1)))) = d.LoginKey);
GO

/* E-mail address of a user: ICAR users -> AI user list -> <login>@<domain from EmailDomains> */
IF OBJECT_ID('dbo.ICAR_Alarm_UserEmail','FN') IS NULL EXEC('CREATE FUNCTION dbo.ICAR_Alarm_UserEmail(@u nvarchar(256)) RETURNS nvarchar(256) AS BEGIN RETURN NULL END');
GO

ALTER FUNCTION dbo.ICAR_Alarm_UserEmail(@u nvarchar(256)) RETURNS nvarchar(256)
AS
BEGIN
    IF NULLIF(LTRIM(@u), N'') IS NULL RETURN NULL;
    IF CHARINDEX(N'@', @u) > 0 AND CHARINDEX(N'\', @u) = 0 RETURN LTRIM(RTRIM(@u));
    DECLARE @key nvarchar(256) = dbo.ICAR_Alarm_UserKey(@u), @e nvarchar(256);
    SELECT TOP 1 @e = NULLIF(LTRIM(r.Email), N'') FROM dbo.ICAR_Alarm_UserRole r WHERE dbo.ICAR_Alarm_UserKey(r.Username) = @key AND NULLIF(LTRIM(r.Email), N'') IS NOT NULL;
    IF @e IS NULL SELECT TOP 1 @e = NULLIF(LTRIM(u.EmailAddress), N'') FROM dbo.ICAR_Alarm_AIUserList u
                  WHERE ISNULL(u.IsDeactivated, 0) = 0 AND dbo.ICAR_Alarm_UserKey(u.UserName) = @key AND NULLIF(LTRIM(u.EmailAddress), N'') IS NOT NULL;
    IF @e IS NULL SELECT TOP 1 @e = d.EmailAddress FROM dbo.ICAR_Alarm_Directory d
                  WHERE d.LoginKey = @key AND d.EmailAddress IS NOT NULL ORDER BY d.Enabled DESC;
    IF @e IS NULL
    BEGIN
        DECLARE @dom nvarchar(100) = UPPER(CASE WHEN CHARINDEX(N'\', @u) > 0 THEN LEFT(@u, CHARINDEX(N'\', @u) - 1) ELSE N'' END),
                @map nvarchar(1000) = N';' + ISNULL(dbo.ICAR_Alarm_Cfg(N'EmailDomains'), N'') + N';', @mail nvarchar(200);
        DECLARE @p int = CHARINDEX(N';' + @dom + N'=', UPPER(@map));
        IF @dom <> N'' AND @p > 0
            SET @mail = SUBSTRING(@map, @p + LEN(@dom) + 2, CHARINDEX(N';', @map, @p + 1) - @p - LEN(@dom) - 2);
        SET @e = RIGHT(@u, CHARINDEX(N'\', REVERSE(@u) + N'\') - 1) + N'@' + ISNULL(NULLIF(LTRIM(@mail), N''), ISNULL(dbo.ICAR_Alarm_Cfg(N'EmailDefaultDomain'), N'maaden.com.sa'));
    END
    RETURN @e;
END;
GO

/* Display name of a user (AI user list, else ICAR users, else the login) */
IF OBJECT_ID('dbo.ICAR_Alarm_UserName','FN') IS NULL EXEC('CREATE FUNCTION dbo.ICAR_Alarm_UserName(@u nvarchar(256)) RETURNS nvarchar(256) AS BEGIN RETURN NULL END');
GO

ALTER FUNCTION dbo.ICAR_Alarm_UserName(@u nvarchar(256)) RETURNS nvarchar(256)
AS
BEGIN
    DECLARE @key nvarchar(256) = dbo.ICAR_Alarm_UserKey(@u), @n nvarchar(256);
    SELECT TOP 1 @n = NULLIF(LTRIM(u.DisplayName), N'') FROM dbo.ICAR_Alarm_AIUserList u
    WHERE ISNULL(u.IsDeactivated, 0) = 0 AND dbo.ICAR_Alarm_UserKey(u.UserName) = @key AND NULLIF(LTRIM(u.DisplayName), N'') IS NOT NULL;
    IF @n IS NULL SELECT TOP 1 @n = d.DisplayName FROM dbo.ICAR_Alarm_Directory d WHERE d.LoginKey = @key AND d.DisplayName IS NOT NULL ORDER BY d.Enabled DESC;
    IF @n IS NULL SELECT TOP 1 @n = NULLIF(LTRIM(r.DisplayName), N'') FROM dbo.ICAR_Alarm_UserRole r WHERE dbo.ICAR_Alarm_UserKey(r.Username) = @key AND NULLIF(LTRIM(r.DisplayName), N'') IS NOT NULL;
    RETURN ISNULL(@n, RIGHT(@u, CHARINDEX(N'\', REVERSE(@u) + N'\') - 1));
END;
GO

/* E-mail list of the users holding an ICAR role at a site */
IF OBJECT_ID('dbo.ICAR_Alarm_RoleEmails','FN') IS NULL EXEC('CREATE FUNCTION dbo.ICAR_Alarm_RoleEmails(@Roles nvarchar(200), @Site nvarchar(20)) RETURNS nvarchar(2000) AS BEGIN RETURN NULL END');
GO

ALTER FUNCTION dbo.ICAR_Alarm_RoleEmails(@Roles nvarchar(200), @Site nvarchar(20)) RETURNS nvarchar(2000)
AS
BEGIN
    RETURN STUFF((SELECT DISTINCT N'; ' + dbo.ICAR_Alarm_UserEmail(u.Username) FROM dbo.ICAR_Alarm_UserRole u
                  WHERE u.Enabled = 1 AND (u.Site IS NULL OR @Site IS NULL OR u.Site = @Site) AND N',' + @Roles + N',' LIKE N'%,' + u.Role + N',%'
                  FOR XML PATH(''), TYPE).value('.', 'nvarchar(2000)'), 1, 2, N'');
END;
GO

/* What is still missing before a record may move to @ToStatus ('' = nothing). One rule set, used by the trigger and the pages. */
IF OBJECT_ID('dbo.ICAR_Alarm_Missing','IF') IS NULL EXEC('CREATE FUNCTION dbo.ICAR_Alarm_Missing(@ID int, @ToStatus nvarchar(30)) RETURNS TABLE AS RETURN SELECT CAST(N'''' AS nvarchar(1000)) AS Missing');
GO

ALTER FUNCTION dbo.ICAR_Alarm_Missing(@ID int, @ToStatus nvarchar(30)) RETURNS TABLE
AS RETURN
SELECT ISNULL(STUFF(
      CASE WHEN @ToStatus IN (N'Open',N'In progress',N'Awaiting MOC',N'Implemented',N'Verified',N'Closed') AND NULLIF(LTRIM(r.Classification), N'') IS NULL THEN N', classification' ELSE N'' END
    + CASE WHEN @ToStatus IN (N'Open',N'In progress',N'Awaiting MOC',N'Implemented',N'Verified',N'Closed') AND c.CreatesIcar = 0 THEN N', a classification that needs an ICAR (this one is monitor only - reject it instead)' ELSE N'' END
    + CASE WHEN @ToStatus IN (N'Open',N'In progress',N'Awaiting MOC',N'Implemented',N'Verified',N'Closed') AND NULLIF(LTRIM(r.ChangeRoute), N'') IS NULL THEN N', change route' ELSE N'' END
    + CASE WHEN @ToStatus IN (N'Open',N'In progress',N'Awaiting MOC',N'Implemented',N'Verified',N'Closed') AND NULLIF(LTRIM(r.ActionType), N'') IS NULL THEN N', action type' ELSE N'' END
    + CASE WHEN @ToStatus IN (N'Open',N'In progress',N'Awaiting MOC',N'Implemented',N'Verified',N'Closed') AND NULLIF(LTRIM(r.ActionText), N'') IS NULL THEN N', action description' ELSE N'' END
    + CASE WHEN @ToStatus IN (N'Open',N'In progress',N'Awaiting MOC',N'Implemented',N'Verified',N'Closed') AND NULLIF(LTRIM(r.OwnerRole), N'') IS NULL THEN N', owner role' ELSE N'' END
    + CASE WHEN @ToStatus IN (N'Open',N'In progress',N'Awaiting MOC',N'Implemented',N'Verified',N'Closed') AND NULLIF(LTRIM(r.Cycle), N'') IS NULL THEN N', cycle' ELSE N'' END
    + CASE WHEN @ToStatus IN (N'Open',N'In progress',N'Awaiting MOC',N'Implemented',N'Verified',N'Closed') AND NULLIF(LTRIM(r.VerificationCriterion), N'') IS NULL THEN N', verification criterion' ELSE N'' END
    + CASE WHEN @ToStatus IN (N'Open',N'In progress',N'Awaiting MOC',N'Implemented',N'Verified',N'Closed') AND dbo.ICAR_Alarm_Cfg(N'RequireMadbIdOnOpen') = N'1' AND NULLIF(LTRIM(r.MADB_ID), N'') IS NULL THEN N', MADB ID' ELSE N'' END
    + CASE WHEN @ToStatus IN (N'Open',N'In progress',N'Awaiting MOC',N'Implemented',N'Verified',N'Closed') AND NULLIF(LTRIM(r.Owner), N'') IS NULL THEN N', owner (named user)' ELSE N'' END
    + CASE WHEN @ToStatus IN (N'Open',N'In progress',N'Awaiting MOC',N'Implemented',N'Verified',N'Closed') AND NULLIF(LTRIM(r.Owner), N'') IS NOT NULL
                AND dbo.ICAR_Alarm_Cfg(N'OwnerMustBeRegistered') = N'1'
                AND NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_UserRole u WHERE dbo.ICAR_Alarm_UserKey(u.Username) = dbo.ICAR_Alarm_UserKey(r.Owner) AND u.Enabled = 1 AND (u.Site IS NULL OR u.Site = r.Site)) THEN N', an owner registered in ICAR users' ELSE N'' END
    + CASE WHEN @ToStatus IN (N'Open',N'In progress',N'Awaiting MOC',N'Implemented',N'Verified',N'Closed') AND r.DueDate IS NULL AND c.DueDays IS NULL THEN N', due date' ELSE N'' END
    + CASE WHEN @ToStatus IN (N'Rejected',N'Cancelled') AND NULLIF(LTRIM(r.Reason), N'') IS NULL THEN N', reason' ELSE N'' END
    + CASE WHEN @ToStatus = N'Awaiting MOC' AND NULLIF(LTRIM(r.ACRNo), N'') IS NULL THEN N', ACR number' ELSE N'' END
    + CASE WHEN @ToStatus IN (N'Implemented',N'Verified',N'Closed') AND r.ActionType = N'Work request' AND NULLIF(LTRIM(r.WRNo), N'') IS NULL THEN N', Oracle work request number' ELSE N'' END
    + CASE WHEN @ToStatus IN (N'Implemented',N'Verified',N'Closed') AND r.ActionType = N'ACR via MOC' AND NULLIF(LTRIM(r.ACRNo), N'') IS NULL THEN N', ACR number' ELSE N'' END
    + CASE WHEN @ToStatus IN (N'Implemented',N'Verified',N'Closed') AND r.ActionType = N'ACR via MOC' AND NULLIF(LTRIM(r.MOCNo), N'') IS NULL THEN N', MOC number' ELSE N'' END
    + CASE WHEN @ToStatus IN (N'Verified',N'Closed') AND r.ActionType = N'ACR via MOC' AND ISNULL(r.MADBUpdated, 0) = 0 THEN N', MADB updated = Yes' ELSE N'' END
    + CASE WHEN @ToStatus = N'Verified' AND ISNULL(c.RequiredWeeks, 0) > 0 AND dbo.ICAR_Alarm_Cfg(N'RequireWeeklyEvidence') = N'1'
                AND (ISNULL(vv.n, 0) < c.RequiredWeeks OR ISNULL(vv.ok, 0) < c.RequiredWeeks)
           THEN N', ' + CAST(c.RequiredWeeks AS nvarchar(5)) + N' qualifying weekly report(s) after implementation (have ' + CAST(ISNULL(vv.ok, 0) AS nvarchar(5)) + N' of the last ' + CAST(ISNULL(vv.n, 0) AS nvarchar(5)) + N')' ELSE N'' END
    + CASE WHEN @ToStatus = N'Verified' AND (ISNULL(c.RequiredWeeks, 0) = 0 OR dbo.ICAR_Alarm_Cfg(N'RequireWeeklyEvidence') <> N'1') AND NULLIF(LTRIM(r.VerificationResult), N'') IS NULL THEN N', verification result / evidence' ELSE N'' END
    + CASE WHEN @ToStatus = N'Closed' AND NULLIF(LTRIM(r.VerificationResult), N'') IS NULL THEN N', verification result / evidence' ELSE N'' END
    , 1, 2, N''), N'') AS Missing
FROM dbo.ICAR_Alarm_Record r
LEFT JOIN dbo.ICAR_Alarm_Classification c ON c.Classification = r.Classification
OUTER APPLY (SELECT COUNT(*) AS n, SUM(CASE WHEN x.MeetsCriterion = 1 THEN 1 ELSE 0 END) AS ok
             FROM (SELECT TOP (ISNULL(c.RequiredWeeks, 0)) v.MeetsCriterion FROM dbo.ICAR_Alarm_Verification v
                   WHERE v.RecordID = r.ID AND r.ImplementedOn IS NOT NULL AND v.PeriodEnd > CAST(r.ImplementedOn AS date)
                   ORDER BY v.PeriodEnd DESC) x) vv
WHERE r.ID = @ID;
GO

/* Register view: one row per ICAR with the workflow flags the pages show */
IF OBJECT_ID('dbo.ICAR_Alarm_Record_V','V') IS NULL EXEC('CREATE VIEW dbo.ICAR_Alarm_Record_V AS SELECT 1 AS x');
GO

ALTER VIEW dbo.ICAR_Alarm_Record_V
AS
SELECT r.ID, r.IcarNo, r.Site, s.PlantName, r.Status, st.Ordering AS StatusOrder, st.Colour AS StatusColour,
       st.IsFinal, st.IsOutstanding, st.IsCommitted, st.OverdueEligible,
       CASE WHEN st.OverdueEligible = 1 AND r.DueDate < CAST(GETDATE() AS date) THEN 1 ELSE 0 END AS Overdue,
       CASE WHEN st.OverdueEligible = 1 AND r.DueDate < CAST(GETDATE() AS date) THEN DATEDIFF(day, r.DueDate, CAST(GETDATE() AS date)) ELSE 0 END AS DaysOverdue,
       CASE WHEN st.OverdueEligible = 1 AND r.DueDate >= CAST(GETDATE() AS date) THEN DATEDIFF(day, CAST(GETDATE() AS date), r.DueDate) END AS DaysToDue,
       DATEDIFF(day, r.CreatedOn, ISNULL(r.ClosedOn, CASE WHEN st.IsFinal = 1 THEN r.StatusChangedOn END)) AS DaysToFinish,
       DATEDIFF(day, r.CreatedOn, GETDATE()) AS AgeDays, ISNULL(r.MADBUpdated, 0) AS MADBUpdatedFlag,
       r.MADB_ID, r.PITag, r.DCSTag, r.AlarmCondition, r.PITag + N' ' + ISNULL(r.AlarmCondition, N'') AS Alarm, r.Description,
       r.AreaGroup, r.Area, r.Priority, r.Activations, r.PeriodStart, r.PeriodEnd, r.Finding,
       r.Classification, r.ChangeRoute, r.ActionType, r.ActionText, r.OwnerRole, r.Owner, r.Cycle, r.DueDate,
       r.WRNo, r.ACRNo, r.MOCNo, r.MADBUpdated, r.VerificationCriterion, r.VerificationResult, r.Reason, r.MeetingRef,
       r.Comments, r.PreviousID, r.Source, r.OpenedOn, r.ImplementedOn, r.VerifiedOn, r.ClosedOn, r.StatusChangedOn,
       r.CreatedOn, r.CreatedBy, r.ModifiedOn, r.ModifiedBy,
       r.OwnerResponse, r.OwnerResponseOn, r.OwnerComment,
       CASE WHEN r.Owner IS NULL THEN NULL ELSE dbo.ICAR_Alarm_UserName(r.Owner) END AS OwnerName,
       CASE WHEN r.Status = N'Draft' AND r.OwnerResponse = N'Rejected' THEN N'Rejected by owner' ELSE r.Status END AS StatusLabel,
       ISNULL(STUFF((SELECT N', ' + t.ToStatus FROM dbo.ICAR_Alarm_Transition t JOIN dbo.ICAR_Alarm_Status ts ON ts.Status = t.ToStatus
                     WHERE t.FromStatus = r.Status ORDER BY ts.Ordering FOR XML PATH(''), TYPE).value('.', 'nvarchar(400)'), 1, 2, N''), N'(final)') AS NextSteps
FROM dbo.ICAR_Alarm_Record r
JOIN dbo.ICAR_Alarm_Status st ON st.Status = r.Status
LEFT JOIN dbo.ICAR_Alarm_Site s ON s.Site = r.Site;
GO

/* Next step checklist: for every record, every allowed next status and what is still missing */
IF OBJECT_ID('dbo.ICAR_Alarm_NextStep_V','V') IS NULL EXEC('CREATE VIEW dbo.ICAR_Alarm_NextStep_V AS SELECT 1 AS x');
GO

ALTER VIEW dbo.ICAR_Alarm_NextStep_V
AS
SELECT r.ID AS RecordID, r.IcarNo, r.Site, r.Status AS CurrentStatus, t.ToStatus AS NextStatus, ts.Ordering, t.Roles AS WhoCanDoIt,
       CASE WHEN m.Missing = N'' THEN N'Ready' ELSE N'Needs: ' + m.Missing END AS Readiness,
       CASE WHEN m.Missing = N'' THEN 1 ELSE 0 END AS IsReady
FROM dbo.ICAR_Alarm_Record r
JOIN dbo.ICAR_Alarm_Transition t ON t.FromStatus = r.Status
JOIN dbo.ICAR_Alarm_Status ts ON ts.Status = t.ToStatus
CROSS APPLY dbo.ICAR_Alarm_Missing(r.ID, t.ToStatus) m;
GO

/* Stage action log with the ICAR */
IF OBJECT_ID('dbo.ICAR_Alarm_Note_V','V') IS NULL EXEC('CREATE VIEW dbo.ICAR_Alarm_Note_V AS SELECT 1 AS x');
GO

ALTER VIEW dbo.ICAR_Alarm_Note_V
AS
SELECT n.ID, n.RecordID, r.IcarNo, r.Site, r.Owner, n.Stage, n.NoteType, n.Note, n.Reference, n.CreatedOn, n.CreatedBy
FROM dbo.ICAR_Alarm_Note n JOIN dbo.ICAR_Alarm_Record r ON r.ID = n.RecordID;
GO

/* the stage is stamped with the ICAR status when the entry is written */
IF OBJECT_ID('dbo.trg_ICAR_Alarm_Note','TR') IS NULL
    EXEC('CREATE TRIGGER dbo.trg_ICAR_Alarm_Note ON dbo.ICAR_Alarm_Note AFTER INSERT AS RETURN');
GO

ALTER TRIGGER dbo.trg_ICAR_Alarm_Note ON dbo.ICAR_Alarm_Note AFTER INSERT
AS
BEGIN
    SET NOCOUNT ON;
    IF EXISTS (SELECT 1 FROM inserted i WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Record r WHERE r.ID = i.RecordID))
        THROW 51030, N'ICAR action log: pick the ICAR the entry is for.', 1;
    UPDATE n SET Stage = r.Status, CreatedOn = ISNULL(n.CreatedOn, GETDATE())
    FROM dbo.ICAR_Alarm_Note n JOIN inserted i ON i.ID = n.ID JOIN dbo.ICAR_Alarm_Record r ON r.ID = n.RecordID;
END;
GO

/* Scheduler hooks: what is waiting to be e-mailed, and marking one sent (used by Send-IcarNotification.ps1) */
IF OBJECT_ID('dbo.ICAR_Alarm_PendingMail_V','V') IS NULL EXEC('CREATE VIEW dbo.ICAR_Alarm_PendingMail_V AS SELECT 1 AS x');
GO

ALTER VIEW dbo.ICAR_Alarm_PendingMail_V
AS
SELECT n.ID, n.Code, n.Site, n.RecordID, n.ToUser, n.Recipients, n.Cc, n.Subject, n.Body, n.Link, n.QueuedOn, n.Attempts
FROM dbo.ICAR_Alarm_Notification n
WHERE n.SentOn IS NULL AND n.CancelledOn IS NULL AND n.Attempts < 10 AND NULLIF(n.Recipients, N'') IS NOT NULL;
GO

IF OBJECT_ID('dbo.ICAR_Alarm_MarkSent','P') IS NULL EXEC('CREATE PROCEDURE dbo.ICAR_Alarm_MarkSent AS RETURN');
GO

ALTER PROCEDURE dbo.ICAR_Alarm_MarkSent @ID bigint, @Error nvarchar(2000) = NULL
AS
BEGIN
    SET NOCOUNT ON;
    UPDATE dbo.ICAR_Alarm_Notification
    SET Attempts = Attempts + 1, SentOn = CASE WHEN @Error IS NULL THEN GETDATE() END, LastError = @Error
    WHERE ID = @ID;
END;
GO

/* ---------- 5. Workflow trigger on the ICAR record ---------- */
IF OBJECT_ID('dbo.trg_ICAR_Alarm_Record','TR') IS NULL
    EXEC('CREATE TRIGGER dbo.trg_ICAR_Alarm_Record ON dbo.ICAR_Alarm_Record AFTER INSERT, UPDATE AS RETURN');
GO

ALTER TRIGGER dbo.trg_ICAR_Alarm_Record ON dbo.ICAR_Alarm_Record AFTER INSERT, UPDATE
AS
BEGIN
    SET NOCOUNT ON;
    IF TRIGGER_NESTLEVEL(@@PROCID) > 1 RETURN;
    IF NOT EXISTS (SELECT 1 FROM inserted) RETURN;
    DECLARE @isInsert bit = CASE WHEN EXISTS (SELECT 1 FROM deleted) THEN 0 ELSE 1 END;
    DECLARE @msg nvarchar(2000), @now datetime = GETDATE(), @today date = CAST(GETDATE() AS date);

    /* a. basic checks */
    SELECT TOP 1 @msg = N'ICAR: site "' + ISNULL(i.Site, N'') + N'" is not set up in ICAR_Alarm_Site.'
    FROM inserted i WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Site s WHERE s.Site = i.Site);
    IF @msg IS NOT NULL THROW 51001, @msg, 1;
    SELECT TOP 1 @msg = N'ICAR: "' + ISNULL(i.Status, N'') + N'" is not an ICAR status. Use one of: Draft, Open, In progress, Awaiting MOC, Implemented, Verified, Closed, Cancelled, Rejected (Overdue is a flag, not a status).'
    FROM inserted i WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Status s WHERE s.Status = i.Status);
    IF @msg IS NOT NULL THROW 51002, @msg, 1;
    SELECT TOP 1 @msg = N'ICAR: classification "' + i.Classification + N'" is not in the classification list.'
    FROM inserted i WHERE i.Classification IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Classification c WHERE c.Classification = i.Classification);
    IF @msg IS NOT NULL THROW 51003, @msg, 1;
    SELECT TOP 1 @msg = N'ICAR: the PI tag is mandatory.' FROM inserted i WHERE NULLIF(LTRIM(i.PITag), N'') IS NULL;
    IF @msg IS NOT NULL THROW 51004, @msg, 1;
    IF @isInsert = 1
    BEGIN
        SELECT TOP 1 @msg = N'ICAR: a new ICAR starts as Draft (or Open when everything for Open is filled in), not "' + i.Status + N'".'
        FROM inserted i WHERE i.Status NOT IN (N'Draft', N'Open');
        IF @msg IS NOT NULL THROW 51005, @msg, 1;
    END
    ELSE
    BEGIN
        /* final records can't be edited (comments only) */
        SELECT TOP 1 @msg = N'ICAR ' + ISNULL(d.IcarNo, CAST(d.ID AS nvarchar(10))) + N' is ' + d.Status + N' and can''t be changed any more (comments only). To reopen a closed ICAR create a new one and put this one''s ID in Previous ICAR.'
        FROM inserted i JOIN deleted d ON d.ID = i.ID JOIN dbo.ICAR_Alarm_Status ds ON ds.Status = d.Status
        WHERE ds.IsFinal = 1 AND (
              i.Status <> d.Status OR ISNULL(i.Site, N'') <> ISNULL(d.Site, N'') OR ISNULL(i.PITag, N'') <> ISNULL(d.PITag, N'')
           OR ISNULL(i.AlarmCondition, N'') <> ISNULL(d.AlarmCondition, N'') OR ISNULL(i.Classification, N'') <> ISNULL(d.Classification, N'')
           OR ISNULL(i.ActionText, N'') <> ISNULL(d.ActionText, N'') OR ISNULL(i.Owner, N'') <> ISNULL(d.Owner, N'')
           OR ISNULL(i.DueDate, '19000101') <> ISNULL(d.DueDate, '19000101') OR ISNULL(i.Reason, N'') <> ISNULL(d.Reason, N'')
           OR ISNULL(i.VerificationResult, N'') <> ISNULL(d.VerificationResult, N'') OR ISNULL(i.WRNo, N'') <> ISNULL(d.WRNo, N'')
           OR ISNULL(i.ACRNo, N'') <> ISNULL(d.ACRNo, N'') OR ISNULL(i.MOCNo, N'') <> ISNULL(d.MOCNo, N'') OR ISNULL(i.MADBUpdated, 0) <> ISNULL(d.MADBUpdated, 0));
        IF @msg IS NOT NULL THROW 51006, @msg, 1;
        SELECT TOP 1 @msg = N'ICAR ' + ISNULL(d.IcarNo, CAST(d.ID AS nvarchar(10))) + N': the ICAR number can''t be changed.'
        FROM inserted i JOIN deleted d ON d.ID = i.ID WHERE ISNULL(i.IcarNo, N'') <> ISNULL(d.IcarNo, N'') AND d.IcarNo IS NOT NULL;
        IF @msg IS NOT NULL THROW 51007, @msg, 1;
        /* status moves must follow the workflow (tab 2) */
        SELECT TOP 1 @msg = N'ICAR ' + ISNULL(d.IcarNo, CAST(d.ID AS nvarchar(10))) + N': ' + d.Status + N' -> ' + i.Status + N' is not allowed. Allowed next: '
             + ISNULL(STUFF((SELECT N', ' + t.ToStatus FROM dbo.ICAR_Alarm_Transition t WHERE t.FromStatus = d.Status FOR XML PATH(''), TYPE).value('.', 'nvarchar(400)'), 1, 2, N''), N'none (final)') + N'.'
        FROM inserted i JOIN deleted d ON d.ID = i.ID
        WHERE i.Status <> d.Status AND NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Transition t WHERE t.FromStatus = d.Status AND t.ToStatus = i.Status);
        IF @msg IS NOT NULL THROW 51008, @msg, 1;
        /* the owner rejecting an Open ICAR must say why (it goes back to the Drafts page) */
        SELECT TOP 1 @msg = N'ICAR ' + ISNULL(d.IcarNo, CAST(d.ID AS nvarchar(10))) + N': to reject the task give the reason (owner comment).'
        FROM inserted i JOIN deleted d ON d.ID = i.ID
        WHERE d.Status = N'Open' AND i.Status = N'Draft' AND (NULLIF(LTRIM(i.OwnerComment), N'') IS NULL OR ISNULL(i.OwnerComment, N'') = ISNULL(d.OwnerComment, N'') AND d.OwnerResponse = N'Rejected');
        IF @msg IS NOT NULL THROW 51011, @msg, 1;
        /* who may move it (only when EnforceRoles = 1) */
        IF dbo.ICAR_Alarm_Cfg(N'EnforceRoles') = N'1'
        BEGIN
            SELECT TOP 1 @msg = N'ICAR ' + ISNULL(d.IcarNo, CAST(d.ID AS nvarchar(10))) + N': ' + ISNULL(i.ModifiedBy, N'(unknown user)') + N' may not move it ' + d.Status + N' -> ' + i.Status + N' (allowed: ' + t.Roles + N').'
            FROM inserted i JOIN deleted d ON d.ID = i.ID
            JOIN dbo.ICAR_Alarm_Transition t ON t.FromStatus = d.Status AND t.ToStatus = i.Status
            WHERE i.Status <> d.Status
              AND NOT (N',' + t.Roles + N',' LIKE N'%,Owner,%' AND i.ModifiedBy IS NOT NULL AND dbo.ICAR_Alarm_UserKey(i.ModifiedBy) = dbo.ICAR_Alarm_UserKey(d.Owner))
              AND NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_UserRole u WHERE dbo.ICAR_Alarm_UserKey(u.Username) = dbo.ICAR_Alarm_UserKey(i.ModifiedBy) AND u.Enabled = 1 AND (u.Site IS NULL OR u.Site = i.Site)
                              AND (u.Role = N'Administrator' OR N',' + t.Roles + N',' LIKE N'%,' + u.Role + N',%'));
            IF @msg IS NOT NULL THROW 51009, @msg, 1;
        END
    END

    /* b. defaults from the classification (route, action type, owner role, verification, due date) */
    UPDATE r SET
        ChangeRoute           = ISNULL(NULLIF(r.ChangeRoute, N''), c.ChangeRoute),
        ActionType            = ISNULL(NULLIF(r.ActionType, N''), c.ActionType),
        OwnerRole             = ISNULL(NULLIF(r.OwnerRole, N''), c.OwnerRole),
        VerificationCriterion = ISNULL(NULLIF(r.VerificationCriterion, N''), c.Verification),
        DueDate               = CASE WHEN r.DueDate IS NULL AND r.Status <> N'Draft' AND st.IsFinal = 0 AND c.DueDays IS NOT NULL THEN DATEADD(day, c.DueDays, @today) ELSE r.DueDate END
    FROM dbo.ICAR_Alarm_Record r
    JOIN inserted i ON i.ID = r.ID
    JOIN dbo.ICAR_Alarm_Status st ON st.Status = r.Status
    JOIN dbo.ICAR_Alarm_Classification c ON c.Classification = r.Classification
    WHERE (r.ChangeRoute IS NULL OR r.ActionType IS NULL OR r.OwnerRole IS NULL OR r.VerificationCriterion IS NULL OR r.DueDate IS NULL);

    /* c. gates: everything the target status needs (same rules the pages show) */
    SELECT TOP 1 @msg = N'ICAR ' + ISNULL(r.IcarNo, N'(new)') + N' can''t be ' + r.Status + N' yet - missing: ' + m.Missing + N'.'
    FROM inserted i
    LEFT JOIN deleted d ON d.ID = i.ID
    JOIN dbo.ICAR_Alarm_Record r ON r.ID = i.ID
    CROSS APPLY dbo.ICAR_Alarm_Missing(r.ID, r.Status) m
    WHERE (d.ID IS NULL OR d.Status <> i.Status) AND r.Status <> N'Draft' AND m.Missing <> N'';
    IF @msg IS NOT NULL THROW 51010, @msg, 1;

    /* d. ICAR number ICAR-<site>-YYYY-nnnn */
    IF EXISTS (SELECT 1 FROM inserted WHERE IcarNo IS NULL)
    BEGIN
        DECLARE @num TABLE (ID int, Site nvarchar(20), Yr int, rn int);
        INSERT @num SELECT i.ID, i.Site, YEAR(ISNULL(i.CreatedOn, @now)), ROW_NUMBER() OVER (PARTITION BY i.Site, YEAR(ISNULL(i.CreatedOn, @now)) ORDER BY i.ID)
        FROM inserted i WHERE i.IcarNo IS NULL;
        INSERT dbo.ICAR_Alarm_Counter (Site, Yr, LastNo)
        SELECT DISTINCT n.Site, n.Yr, 0 FROM @num n
        WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Counter c WITH (UPDLOCK, HOLDLOCK) WHERE c.Site = n.Site AND c.Yr = n.Yr);
        DECLARE @base TABLE (Site nvarchar(20), Yr int, BaseNo int);
        UPDATE c SET LastNo = c.LastNo + k.cnt
        OUTPUT inserted.Site, inserted.Yr, deleted.LastNo INTO @base
        FROM dbo.ICAR_Alarm_Counter c WITH (UPDLOCK, HOLDLOCK)
        JOIN (SELECT Site, Yr, COUNT(*) AS cnt FROM @num GROUP BY Site, Yr) k ON k.Site = c.Site AND k.Yr = c.Yr;
        UPDATE r SET IcarNo = s.NumberPrefix + N'-' + CAST(n.Yr AS nvarchar(4)) + N'-' + RIGHT(N'000' + CAST(b.BaseNo + n.rn AS nvarchar(10)), CASE WHEN b.BaseNo + n.rn > 9999 THEN 5 ELSE 4 END)
        FROM dbo.ICAR_Alarm_Record r JOIN @num n ON n.ID = r.ID JOIN @base b ON b.Site = n.Site AND b.Yr = n.Yr JOIN dbo.ICAR_Alarm_Site s ON s.Site = n.Site;
    END

    /* e. workflow timestamps */
    UPDATE r SET
        StatusChangedOn = @now,
        OpenedOn        = CASE WHEN r.Status = N'Open' AND r.OpenedOn IS NULL THEN @now ELSE r.OpenedOn END,
        ImplementedOn   = CASE WHEN r.Status = N'Implemented' THEN @now WHEN r.Status IN (N'In progress', N'Awaiting MOC') THEN NULL ELSE r.ImplementedOn END,
        VerifiedOn      = CASE WHEN r.Status = N'Verified' THEN @now WHEN r.Status IN (N'In progress', N'Awaiting MOC', N'Implemented') THEN NULL ELSE r.VerifiedOn END,
        ClosedOn        = CASE WHEN r.Status = N'Closed' THEN @now ELSE r.ClosedOn END,
        OwnerResponse   = CASE WHEN d.Status = N'Open' AND r.Status = N'Draft' THEN N'Rejected'
                               WHEN d.Status = N'Open' AND r.Status = N'In progress' THEN N'Accepted'
                               WHEN r.Status = N'Open' THEN NULL ELSE r.OwnerResponse END,
        OwnerResponseOn = CASE WHEN d.Status = N'Open' AND r.Status IN (N'Draft', N'In progress') THEN @now WHEN r.Status = N'Open' THEN NULL ELSE r.OwnerResponseOn END,
        ModifiedOn      = ISNULL(r.ModifiedOn, @now),
        CreatedOn       = ISNULL(r.CreatedOn, @now),
        Source          = ISNULL(r.Source, N'Manual'),
        MADBUpdated     = ISNULL(r.MADBUpdated, 0)
    FROM dbo.ICAR_Alarm_Record r JOIN inserted i ON i.ID = r.ID LEFT JOIN deleted d ON d.ID = i.ID
    WHERE d.ID IS NULL OR d.Status <> i.Status;

    /* f. audit trail (FDR-037) */
    INSERT dbo.ICAR_Alarm_Event (RecordID, EventOn, Actor, EventType, FromValue, ToValue, Note)
    SELECT i.ID, @now, ISNULL(i.CreatedBy, i.ModifiedBy), N'Created', NULL, i.Status, N'Source: ' + ISNULL(i.Source, N'Manual') + ISNULL(N'; ' + i.Finding, N'')
    FROM inserted i LEFT JOIN deleted d ON d.ID = i.ID WHERE d.ID IS NULL
    UNION ALL
    SELECT i.ID, @now, i.ModifiedBy, N'Status', d.Status, i.Status,
           CASE WHEN d.Status = N'Open' AND i.Status = N'Draft' THEN N'Rejected by owner ' + ISNULL(d.Owner, N'') + N': ' + ISNULL(i.OwnerComment, N'')
                WHEN d.Status = N'Open' AND i.Status = N'In progress' THEN N'Accepted by owner' + ISNULL(N': ' + NULLIF(LTRIM(i.OwnerComment), N''), N'')
                WHEN i.Status IN (N'Rejected', N'Cancelled') THEN N'Reason: ' + ISNULL(i.Reason, N'')
                WHEN i.Status IN (N'Verified', N'Closed') THEN N'Evidence: ' + ISNULL(i.VerificationResult, N'(weekly reports)')
                WHEN i.Status = N'Implemented' THEN N'WR ' + ISNULL(i.WRNo, N'-') + N' / ACR ' + ISNULL(i.ACRNo, N'-') + N' / MOC ' + ISNULL(i.MOCNo, N'-') END
    FROM inserted i JOIN deleted d ON d.ID = i.ID WHERE i.Status <> d.Status
    UNION ALL
    SELECT i.ID, @now, i.ModifiedBy, N'Owner', d.Owner, i.Owner, NULL
    FROM inserted i JOIN deleted d ON d.ID = i.ID WHERE ISNULL(i.Owner, N'') <> ISNULL(d.Owner, N'')
    UNION ALL
    SELECT r.ID, @now, i.ModifiedBy, N'Due date', CONVERT(nvarchar(10), d.DueDate, 120), CONVERT(nvarchar(10), r.DueDate, 120), NULL
    FROM inserted i JOIN deleted d ON d.ID = i.ID JOIN dbo.ICAR_Alarm_Record r ON r.ID = i.ID
    WHERE ISNULL(r.DueDate, '19000101') <> ISNULL(d.DueDate, '19000101')
    UNION ALL
    SELECT i.ID, @now, i.ModifiedBy, N'Classification', d.Classification, i.Classification, NULL
    FROM inserted i JOIN deleted d ON d.ID = i.ID WHERE ISNULL(i.Classification, N'') <> ISNULL(d.Classification, N'')
    UNION ALL
    SELECT i.ID, @now, i.ModifiedBy, N'MADB updated', CASE ISNULL(d.MADBUpdated, 0) WHEN 1 THEN N'Yes' ELSE N'No' END, CASE ISNULL(i.MADBUpdated, 0) WHEN 1 THEN N'Yes' ELSE N'No' END, NULL
    FROM inserted i JOIN deleted d ON d.ID = i.ID WHERE ISNULL(i.MADBUpdated, 0) <> ISNULL(d.MADBUpdated, 0);

    /* g. notifications (queued; sent by the scheduler task / ICAR_Alarm_SendMail) */
    DECLARE @own nvarchar(1000) = ISNULL(NULLIF(dbo.ICAR_Alarm_Cfg(N'OwnerPageUrl'), N''), ISNULL(dbo.ICAR_Alarm_Cfg(N'PortalUrl'), N'')),
            @drf nvarchar(1000) = ISNULL(NULLIF(dbo.ICAR_Alarm_Cfg(N'DraftsPageUrl'), N''), ISNULL(dbo.ICAR_Alarm_Cfg(N'PortalUrl'), N'')),
            @opn nvarchar(1000) = ISNULL(NULLIF(dbo.ICAR_Alarm_Cfg(N'OpenTasksPageUrl'), N''), ISNULL(dbo.ICAR_Alarm_Cfg(N'PortalUrl'), N''));
    ;WITH ch AS (
        SELECT r.*, s.PlantName, CASE WHEN d.ID IS NULL THEN NULL ELSE d.Status END AS OldStatus, d.Owner AS OldOwner
        FROM inserted i JOIN dbo.ICAR_Alarm_Record r ON r.ID = i.ID JOIN dbo.ICAR_Alarm_Site s ON s.Site = r.Site
        LEFT JOIN deleted d ON d.ID = i.ID),
    q AS (
        SELECT ch.*, N'N1' AS Code, N'N1|' + CAST(ch.ID AS nvarchar(10)) + N'|' + ISNULL(ch.Owner, N'') + N'|' + CONVERT(nvarchar(23), @now, 121) AS EventKey
        FROM ch WHERE ch.Status = N'Open' AND ch.Owner IS NOT NULL
          AND (ISNULL(ch.OldStatus, N'Draft') = N'Draft' OR ISNULL(ch.OldOwner, N'') <> ch.Owner)
        UNION ALL
        SELECT ch.*, N'N1R', N'N1R|' + CAST(ch.ID AS nvarchar(10)) + N'|' + CONVERT(nvarchar(23), @now, 121) FROM ch WHERE ch.Status = N'Draft' AND ch.OldStatus = N'Open'
        UNION ALL
        SELECT ch.*, N'N5', N'N5|' + CAST(ch.ID AS nvarchar(10)) + N'|' + ISNULL(CONVERT(nvarchar(19), ch.ImplementedOn, 120), N'') FROM ch WHERE ch.Status = N'Implemented' AND ISNULL(ch.OldStatus, N'') <> N'Implemented'
        UNION ALL
        SELECT ch.*, N'N6', N'N6|' + CAST(ch.ID AS nvarchar(10)) FROM ch WHERE ch.Status = N'Closed' AND ISNULL(ch.OldStatus, N'') <> N'Closed')
    INSERT dbo.ICAR_Alarm_Notification (EventKey, Code, Site, RecordID, ToUser, Recipients, Cc, Subject, Body, Link)
    SELECT q.EventKey, q.Code, q.Site, q.ID,
           CASE WHEN q.Code IN (N'N1', N'N6') THEN q.Owner END,
           CASE WHEN q.Code IN (N'N1', N'N6') THEN dbo.ICAR_Alarm_UserEmail(q.Owner) ELSE dbo.ICAR_Alarm_RoleEmails(N'Champion', q.Site) END,
           CASE WHEN q.Code IN (N'N1', N'N6') THEN dbo.ICAR_Alarm_RoleEmails(N'Champion', q.Site) WHEN q.Code = N'N1R' THEN dbo.ICAR_Alarm_RoleEmails(N'ART', q.Site) END,
           N'[' + q.PlantName + N' ICAR ' + q.IcarNo + N'] ' +
           CASE q.Code WHEN N'N1' THEN N'Action assigned: ' + q.PITag + N' ' + ISNULL(q.AlarmCondition, N'')
                       WHEN N'N1R' THEN N'Rejected by the owner - re-assign: ' + q.PITag + N' ' + ISNULL(q.AlarmCondition, N'')
                       WHEN N'N5' THEN N'Implemented - verify' ELSE N'Closed' END,
           CASE q.Code
             WHEN N'N1' THEN N'Dear ' + dbo.ICAR_Alarm_UserName(q.Owner) + N',' + NCHAR(10) + NCHAR(10) +
                             N'You have been assigned ICAR ' + q.IcarNo + N': ' + ISNULL(q.ActionText, N'') + NCHAR(10) +
                             N'Alarm: ' + q.PITag + N' ' + ISNULL(q.AlarmCondition, N'') + N' - ' + ISNULL(q.Description, N'') + NCHAR(10) +
                             N'Classification: ' + ISNULL(q.Classification, N'') + N'. Action type: ' + ISNULL(q.ActionType, N'') + N'. Due: ' + ISNULL(CONVERT(nvarchar(11), q.DueDate, 106), N'-') + N'.' + NCHAR(10) + NCHAR(10) +
                             N'Please accept or reject the task on your ICAR Owner page and record the WR / ACR / MOC reference in ICAR:' + NCHAR(10) + @own
             WHEN N'N1R' THEN N'ICAR ' + q.IcarNo + N' (' + q.PITag + N' ' + ISNULL(q.AlarmCondition, N'') + N') was rejected by the owner ' + ISNULL(dbo.ICAR_Alarm_UserName(q.OldOwner), N'') + N'.' + NCHAR(10) +
                             N'Reason: ' + ISNULL(q.OwnerComment, N'') + NCHAR(10) + N'It is back on the ICAR Drafts page to re-assign or reject: ' + @drf
             WHEN N'N5' THEN N'ICAR ' + q.IcarNo + N' was implemented (WR ' + ISNULL(q.WRNo, N'-') + N' / ACR ' + ISNULL(q.ACRNo, N'-') + N' / MOC ' + ISNULL(q.MOCNo, N'-') + N').' + NCHAR(10) +
                             N'Verify on the next weekly report: ' + ISNULL(q.VerificationCriterion, N'') + NCHAR(10) + N'Link: ' + @opn
             ELSE N'ICAR ' + q.IcarNo + N' (' + q.PITag + N' ' + ISNULL(q.AlarmCondition, N'') + N') is closed. Thank you.' END,
           CASE q.Code WHEN N'N1' THEN @own WHEN N'N1R' THEN @drf WHEN N'N5' THEN @opn ELSE @own END
    FROM q
    WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Notification n WHERE n.EventKey = q.EventKey);
END;
GO

/* Records are never deleted except unreviewed Drafts (use Rejected / Cancelled) */
IF OBJECT_ID('dbo.trg_ICAR_Alarm_Record_Delete','TR') IS NULL
    EXEC('CREATE TRIGGER dbo.trg_ICAR_Alarm_Record_Delete ON dbo.ICAR_Alarm_Record INSTEAD OF DELETE AS RETURN');
GO

ALTER TRIGGER dbo.trg_ICAR_Alarm_Record_Delete ON dbo.ICAR_Alarm_Record INSTEAD OF DELETE
AS
BEGIN
    SET NOCOUNT ON;
    IF EXISTS (SELECT 1 FROM deleted WHERE Status <> N'Draft')
        THROW 51020, N'ICAR: only Draft ICARs can be deleted. Set the status to Rejected or Cancelled (with a reason) instead.', 1;
    DELETE e FROM dbo.ICAR_Alarm_Event e JOIN deleted d ON d.ID = e.RecordID;
    DELETE n FROM dbo.ICAR_Alarm_Note n JOIN deleted d ON d.ID = n.RecordID;
    DELETE r FROM dbo.ICAR_Alarm_Record r JOIN deleted d ON d.ID = r.ID;
END;
GO

/* ---------- 6. Weekly screening (workflow step 1 and step 8 evidence) ---------- */
IF OBJECT_ID('dbo.ICAR_Alarm_WeeklyRun','P') IS NULL EXEC('CREATE PROCEDURE dbo.ICAR_Alarm_WeeklyRun AS RETURN');
GO

ALTER PROCEDURE dbo.ICAR_Alarm_WeeklyRun
    @Site nvarchar(20), @PeriodEnd date = NULL, @Actor nvarchar(256) = N'Weekly run',
    @Drafts int = NULL OUTPUT, @Observations int = NULL OUTPUT, @Verifications int = NULL OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @syn nvarchar(300), @plant nvarchar(100), @match nvarchar(20), @sql nvarchar(max);
    SELECT @syn = QUOTENAME(SCHEMA_NAME(sy.schema_id)) + N'.' + QUOTENAME(sy.name), @plant = s.PlantName, @match = s.AreaMatch
    FROM dbo.ICAR_Alarm_Site s JOIN sys.synonyms sy ON sy.name = s.SourceSynonym WHERE s.Site = @Site AND s.Enabled = 1;
    IF @syn IS NULL BEGIN DECLARE @m nvarchar(400) = N'ICAR weekly run: site ' + ISNULL(@Site, N'(null)') + N' is not enabled or its alarm synonym is missing.'; THROW 51030, @m, 1; END;

    SET @PeriodEnd = ISNULL(@PeriodEnd, CAST(GETDATE() AS date));
    DECLARE @E datetime = @PeriodEnd, @S datetime = DATEADD(day, -7, @PeriodEnd);
    DECLARE @L datetime = DATEADD(day, -CAST(ISNULL(dbo.ICAR_Alarm_Cfg(N'LookbackDays'), N'7') AS int), @S);
    DECLARE @topN int = CAST(ISNULL(dbo.ICAR_Alarm_Cfg(N'DraftTopN'), N'10') AS int),
            @maxD int = CAST(ISNULL(dbo.ICAR_Alarm_Cfg(N'MaxDraftsPerRun'), N'20') AS int),
            @chs  int = CAST(ISNULL(dbo.ICAR_Alarm_Cfg(N'ChatterSeconds'), N'60') AS int),
            @fls  int = CAST(ISNULL(dbo.ICAR_Alarm_Cfg(N'FleetingSeconds'), N'10') AS int),
            @flp  int = CAST(ISNULL(dbo.ICAR_Alarm_Cfg(N'FleetingPct'), N'50') AS int),
            @flm  int = CAST(ISNULL(dbo.ICAR_Alarm_Cfg(N'FleetingMinActivations'), N'10') AS int),
            @sth  int = CAST(ISNULL(dbo.ICAR_Alarm_Cfg(N'StandingHours'), N'24') AS int);
    DECLARE @faults nvarchar(400) = N',' + REPLACE(ISNULL(dbo.ICAR_Alarm_Cfg(N'FaultConditions'), N'IOP,IOP-,CNF,OOP'), N' ', N'') + N',';

    /* events of the window (+ look-back for standing alarms) */
    CREATE TABLE #ev (Ts datetime2(3) NOT NULL, Tag nvarchar(256) NOT NULL, Cond nvarchar(100) NOT NULL, Descr nvarchar(512) NULL,
                      IsAct bit NOT NULL, Ann bit NOT NULL, Pri nvarchar(200) NULL);
    SET @sql = N'INSERT #ev (Ts, Tag, Cond, Descr, IsAct, Ann, Pri)
SELECT t.[TimeStamp], t.[Source], t.[Condition], t.[Description],
       CASE WHEN t.[ActiveState] = N''ACTIVE'' THEN 1 ELSE 0 END,
       CASE WHEN t.[ActiveState] = N''ACTIVE'' AND t.[AckRequired] = N''ACKREQD'' AND ISNULL(t.[Priority], N'''') <> N''Logging'' THEN 1 ELSE 0 END,
       t.[Priority]
FROM ' + @syn + N' t WITH (NOLOCK)
WHERE t.[TimeStamp] >= @L AND t.[TimeStamp] < @E AND t.[Condition] <> N'''' AND t.[Source] IS NOT NULL AND t.[Condition] IS NOT NULL';
    EXEC sp_executesql @sql, N'@L datetime, @E datetime', @L = @L, @E = @E;
    CREATE CLUSTERED INDEX cx ON #ev (Tag, Cond, Ts);

    /* per alarm (tag + condition) statistics for the week */
    ;WITH seq AS (
        SELECT e.*, LAG(e.Ts, 2) OVER (PARTITION BY e.Tag, e.Cond, e.Ann ORDER BY e.Ts) AS Ts2Before,
               LEAD(e.Ts) OVER (PARTITION BY e.Tag, e.Cond ORDER BY e.Ts) AS NextTs,
               LEAD(e.IsAct) OVER (PARTITION BY e.Tag, e.Cond ORDER BY e.Ts) AS NextIsAct,
               ROW_NUMBER() OVER (PARTITION BY e.Tag, e.Cond ORDER BY e.Ts DESC) AS rLast
        FROM #ev e)
    SELECT s.Tag, s.Cond,
           SUM(CASE WHEN s.Ann = 1 AND s.Ts >= @S THEN 1 ELSE 0 END) AS Act,
           SUM(CASE WHEN s.Ann = 1 AND s.Ts >= @S AND s.Ts2Before IS NOT NULL AND DATEDIFF(second, s.Ts2Before, s.Ts) <= @chs THEN 1 ELSE 0 END) AS Chatter,
           SUM(CASE WHEN s.Ann = 1 AND s.Ts >= @S AND s.NextIsAct = 0 AND DATEDIFF(second, s.Ts, s.NextTs) < @fls THEN 1 ELSE 0 END) AS Fleet,
           MAX(CASE WHEN s.rLast = 1 AND s.IsAct = 1 AND DATEDIFF(hour, s.Ts, @E) >= @sth THEN DATEDIFF(hour, s.Ts, @E) END) AS StandH,
           MAX(s.Descr) AS Descr, MAX(CASE WHEN s.Ann = 1 THEN s.Pri END) AS Pri
    INTO #st FROM seq s GROUP BY s.Tag, s.Cond;
    DELETE #st WHERE Act = 0 AND StandH IS NULL;

    /* area per distinct tag (string work on distinct tags only) */
    SELECT DISTINCT Tag INTO #tags FROM #st;
    SELECT t.Tag, a.AreaGroup, a.Area INTO #area
    FROM #tags t
    OUTER APPLY (SELECT TOP 1 m.AreaGroup, m.Area FROM dbo.ICAR_Alarm_AreaMap m
                 WHERE m.Site = @Site AND ((@match = N'Left5' AND LEFT(t.Tag, LEN(m.Code)) = m.Code)
                                        OR (@match = N'Contains' AND CHARINDEX(m.Code, UPPER(LTRIM(t.Tag))) > 0))
                 ORDER BY CASE WHEN SUBSTRING(UPPER(LTRIM(t.Tag)), 2, LEN(m.Code)) = m.Code THEN 0 WHEN LEFT(UPPER(LTRIM(t.Tag)), LEN(m.Code)) = m.Code THEN 1 ELSE 2 END,
                          CHARINDEX(m.Code, UPPER(LTRIM(t.Tag))), LEN(m.Code) DESC) a;

    /* rank, finding, suggested classification (first match by AutoPrecedence) */
    SELECT st.*, ROW_NUMBER() OVER (ORDER BY st.Act DESC, st.Tag, st.Cond) AS RankNo,
           ar.AreaGroup, ar.Area,
           CASE WHEN CHARINDEX(N',' + st.Cond + N',', @faults) > 0 AND st.Act > 0 THEN 1 ELSE 0 END AS IsFault,
           CASE WHEN st.Chatter > 0 THEN 1 ELSE 0 END AS IsChatter,
           CASE WHEN st.Act >= @flm AND st.Fleet * 100 >= @flp * st.Act THEN 1 ELSE 0 END AS IsFleet,
           CASE WHEN st.StandH IS NOT NULL THEN 1 ELSE 0 END AS IsStanding,
           CASE WHEN st.Act > 0 AND (NULLIF(LTRIM(st.Pri), N'') IS NULL OR st.Pri IN (N'Ambiguous', N'Unresolved')) THEN 1 ELSE 0 END AS IsGap
    INTO #rk FROM #st st LEFT JOIN #area ar ON ar.Tag = st.Tag;

    SELECT r.*, cls.Classification AS Suggested,
           STUFF(  CASE WHEN r.RankNo <= @topN AND r.Act > 0 THEN N'; top-' + CAST(@topN AS nvarchar(5)) + N' #' + CAST(r.RankNo AS nvarchar(5)) ELSE N'' END
                 + N'; ' + CAST(r.Act AS nvarchar(10)) + N' activations'
                 + CASE WHEN r.IsChatter = 1 THEN N'; chattering ' + CAST(r.Chatter AS nvarchar(10)) + N'x (3 in ' + CAST(@chs AS nvarchar(5)) + N' s)' ELSE N'' END
                 + CASE WHEN r.Fleet > 0 AND r.Act > 0 THEN N'; fleeting ' + CAST(r.Fleet * 100 / r.Act AS nvarchar(5)) + N'%' ELSE N'' END
                 + CASE WHEN r.IsStanding = 1 THEN N'; standing ' + CAST(r.StandH AS nvarchar(10)) + N' h at end of week' ELSE N'' END
                 + CASE WHEN r.IsFault = 1 THEN N'; instrument fault condition ' + r.Cond ELSE N'' END
                 + CASE WHEN r.IsGap = 1 THEN N'; priority missing / ambiguous' ELSE N'' END, 1, 2, N'') AS Finding
    INTO #fd FROM #rk r
    OUTER APPLY (SELECT TOP 1 c.Classification FROM dbo.ICAR_Alarm_Classification c
                 WHERE c.AutoPrecedence IS NOT NULL AND c.CreatesIcar = 1 AND (
                       (c.Classification = N'Instrument fault' AND r.IsFault = 1)
                    OR (c.Classification = N'Nuisance - chattering' AND r.IsChatter = 1)
                    OR (c.Classification = N'Nuisance - fleeting' AND r.IsFleet = 1)
                    OR (c.Classification = N'Standing / stale' AND r.IsStanding = 1)
                    OR (c.Classification = N'Data / configuration gap' AND r.IsGap = 1)
                    OR (c.Classification = N'Bad actor' AND r.RankNo <= @topN AND r.Act > 0))
                 ORDER BY c.AutoPrecedence) cls;

    /* observations (kept for trends and verification): top 200, every finding, every alarm with an open ICAR */
    DELETE o FROM dbo.ICAR_Alarm_Observation o WHERE o.Site = @Site AND o.PeriodEnd = @PeriodEnd;
    INSERT dbo.ICAR_Alarm_Observation (Site, PeriodEnd, PITag, AlarmCondition, Description, AreaGroup, Area, Priority, Activations, ChatterEvents, FleetingCount, StandingHours, RankNo, Finding, SuggestedClass)
    SELECT @Site, @PeriodEnd, f.Tag, f.Cond, f.Descr, f.AreaGroup, f.Area, LEFT(f.Pri, 30), f.Act, f.Chatter, f.Fleet, f.StandH, f.RankNo, f.Finding, f.Suggested
    FROM #fd f
    WHERE f.RankNo <= 200 OR f.Suggested IS NOT NULL
       OR EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Record r JOIN dbo.ICAR_Alarm_Status s ON s.Status = r.Status
                  WHERE r.Site = @Site AND r.PITag = f.Tag AND r.AlarmCondition = f.Cond AND s.IsFinal = 0);
    SET @Observations = @@ROWCOUNT;

    /* new Draft ICARs: findings not already covered by an active ICAR (top-N first, then by activations) */
    ;WITH cand AS (
        SELECT f.*, ROW_NUMBER() OVER (ORDER BY CASE WHEN f.RankNo <= @topN THEN 0 ELSE 1 END, f.Act DESC, f.Tag) AS pick
        FROM #fd f
        WHERE f.Suggested IS NOT NULL AND (ISNULL(dbo.ICAR_Alarm_Cfg(N'DraftsTopOnly'), N'1') <> N'1' OR (f.RankNo <= @topN AND f.Act > 0))
          AND NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Record r JOIN dbo.ICAR_Alarm_Status s ON s.Status = r.Status
                          WHERE r.Site = @Site AND r.PITag = f.Tag AND r.AlarmCondition = f.Cond AND s.IsFinal = 0)
          AND NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Record r
                          WHERE r.Site = @Site AND r.PITag = f.Tag AND r.AlarmCondition = f.Cond AND r.PeriodEnd = @PeriodEnd))
    INSERT dbo.ICAR_Alarm_Record (Site, Status, PITag, AlarmCondition, Description, AreaGroup, Area, Priority, Activations,
                                  PeriodStart, PeriodEnd, Finding, Classification, Cycle, PreviousID, Source, CreatedBy, ModifiedBy)
    SELECT @Site, N'Draft', c.Tag, c.Cond, c.Descr, c.AreaGroup, c.Area, LEFT(c.Pri, 30), c.Act,
           CAST(@S AS date), @PeriodEnd, c.Finding, c.Suggested,
           CASE WHEN c.RankNo <= @topN THEN N'Weekly cycle 1 (top-10)' ELSE N'Weekly cycle 2' END,
           (SELECT MAX(r.ID) FROM dbo.ICAR_Alarm_Record r WHERE r.Site = @Site AND r.PITag = c.Tag AND r.AlarmCondition = c.Cond AND r.Status = N'Closed'),
           N'Weekly run', @Actor, @Actor
    FROM cand c WHERE c.pick <= @maxD
    ORDER BY c.pick;
    SET @Drafts = @@ROWCOUNT;

    /* step 8 evidence: did each implemented ICAR meet its criterion on this week's report? */
    INSERT dbo.ICAR_Alarm_Verification (RecordID, PeriodEnd, MeetsCriterion, Evidence, IsAuto, RecordedBy)
    SELECT r.ID, @PeriodEnd, v.Meets,
           N'Auto (week to ' + CONVERT(nvarchar(10), @PeriodEnd, 120) + N'): ' + ISNULL(CAST(f.Act AS nvarchar(10)), N'0') + N' activations'
           + ISNULL(N', rank #' + CAST(f.RankNo AS nvarchar(10)), N', not in the list')
           + ISNULL(N', chattering ' + CAST(NULLIF(f.Chatter, 0) AS nvarchar(10)) + N'x', N'')
           + ISNULL(N', fleeting ' + CAST(NULLIF(f.Fleet, 0) AS nvarchar(10)), N'')
           + ISNULL(N', standing ' + CAST(f.StandH AS nvarchar(10)) + N' h', N'')
           + CASE WHEN r.Classification = N'Instrument fault' THEN N', fault-condition activations on the tag: ' + CAST(ISNULL(ft.n, 0) AS nvarchar(10)) ELSE N'' END,
           1, @Actor
    FROM dbo.ICAR_Alarm_Record r
    LEFT JOIN #fd f ON f.Tag = r.PITag AND f.Cond = r.AlarmCondition
    OUTER APPLY (SELECT SUM(x.Act) AS n FROM #fd x WHERE x.Tag = r.PITag AND CHARINDEX(N',' + x.Cond + N',', @faults) > 0) ft
    OUTER APPLY (SELECT TOP 1 o.FleetingCount FROM dbo.ICAR_Alarm_Observation o
                 WHERE o.Site = r.Site AND o.PITag = r.PITag AND o.AlarmCondition = r.AlarmCondition AND o.PeriodEnd <= CAST(r.ImplementedOn AS date)
                 ORDER BY o.PeriodEnd DESC) base
    CROSS APPLY (SELECT CAST(CASE r.Classification
                    WHEN N'Nuisance - chattering' THEN CASE WHEN ISNULL(f.Chatter, 0) = 0 AND ISNULL(f.RankNo, 999999) > @topN THEN 1 ELSE 0 END
                    WHEN N'Nuisance - fleeting'   THEN CASE WHEN ISNULL(f.Fleet, 0) < ISNULL(base.FleetingCount, ISNULL(f.Fleet, 0) + 1) THEN 1 ELSE 0 END
                    WHEN N'Bad actor'             THEN CASE WHEN ISNULL(f.RankNo, 999999) > @topN OR ISNULL(f.Act, 0) = 0 THEN 1 ELSE 0 END
                    WHEN N'Instrument fault'      THEN CASE WHEN ISNULL(ft.n, 0) = 0 THEN 1 ELSE 0 END
                    WHEN N'Standing / stale'      THEN CASE WHEN f.StandH IS NULL THEN 1 ELSE 0 END
                    WHEN N'Data / configuration gap' THEN CASE WHEN f.Tag IS NOT NULL AND f.Act > 0 AND NULLIF(LTRIM(f.Pri), N'') IS NOT NULL AND f.Pri NOT IN (N'Ambiguous', N'Unresolved') THEN 1 ELSE 0 END
                 END AS bit) AS Meets) v
    WHERE r.Site = @Site AND r.Status IN (N'Implemented', N'Verified') AND r.ImplementedOn IS NOT NULL AND CAST(r.ImplementedOn AS date) <= CAST(@S AS date)
      AND v.Meets IS NOT NULL
      AND NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Verification x WHERE x.RecordID = r.ID AND x.PeriodEnd = @PeriodEnd);
    SET @Verifications = @@ROWCOUNT;

    /* N0: weekly report issued */
    DECLARE @top nvarchar(max) = STUFF((SELECT TOP (@topN) NCHAR(10) + N'  #' + CAST(f.RankNo AS nvarchar(5)) + N'  ' + f.Tag + N' ' + f.Cond + N'  ' + CAST(f.Act AS nvarchar(10)) + N' activations  ' + ISNULL(f.Suggested, N'')
                                        FROM #fd f WHERE f.Act > 0 ORDER BY f.RankNo FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)'), 1, 1, N'');
    INSERT dbo.ICAR_Alarm_Notification (EventKey, Code, Site, RecordID, Recipients, Subject, Body)
    SELECT N'N0|' + @Site + N'|' + CONVERT(nvarchar(10), @PeriodEnd, 120), N'N0', @Site, NULL,
           dbo.ICAR_Alarm_RoleEmails(N'Champion,ART', @Site),
           N'[' + @plant + N'] Weekly alarm report and bad-actor list - week to ' + CONVERT(nvarchar(11), @PeriodEnd, 106),
           N'Top-' + CAST(@topN AS nvarchar(5)) + N' bad actors for ' + CONVERT(nvarchar(11), @S, 106) + N' - ' + CONVERT(nvarchar(11), DATEADD(day, -1, @E), 106) + N':' + NCHAR(10) + ISNULL(@top, N'  (no annunciated alarms)') + NCHAR(10) + NCHAR(10)
           + CAST(@Drafts AS nvarchar(10)) + N' draft ICAR item(s) created for review at the ART meeting. Link: ' + ISNULL(NULLIF(dbo.ICAR_Alarm_Cfg(N'DraftsPageUrl'), N''), ISNULL(dbo.ICAR_Alarm_Cfg(N'PortalUrl'), N''))
    WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Notification n WHERE n.EventKey = N'N0|' + @Site + N'|' + CONVERT(nvarchar(10), @PeriodEnd, 120));
END;
GO

/* ---------- 7. Daily due-date checks (N2 reminder, N3 overdue, N4 escalation) ---------- */
IF OBJECT_ID('dbo.ICAR_Alarm_DailyRun','P') IS NULL EXEC('CREATE PROCEDURE dbo.ICAR_Alarm_DailyRun AS RETURN');
GO

ALTER PROCEDURE dbo.ICAR_Alarm_DailyRun @Site nvarchar(20) = NULL, @Queued int = NULL OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @today date = CAST(GETDATE() AS date), @link nvarchar(1000) = ISNULL(NULLIF(dbo.ICAR_Alarm_Cfg(N'OwnerPageUrl'), N''), ISNULL(dbo.ICAR_Alarm_Cfg(N'PortalUrl'), N'')),
            @opn nvarchar(1000) = ISNULL(NULLIF(dbo.ICAR_Alarm_Cfg(N'OpenTasksPageUrl'), N''), ISNULL(dbo.ICAR_Alarm_Cfg(N'PortalUrl'), N''));
    DECLARE @rem int = CAST(ISNULL(dbo.ICAR_Alarm_Cfg(N'ReminderDays'), N'3') AS int), @esc int = CAST(ISNULL(dbo.ICAR_Alarm_Cfg(N'EscalationDays'), N'7') AS int);
    DECLARE @n TABLE (EventKey nvarchar(200), Code nvarchar(5), Site nvarchar(20), RecordID int, ToUser nvarchar(256), Recipients nvarchar(2000), Cc nvarchar(2000), Subject nvarchar(400), Body nvarchar(max), Link nvarchar(1000));

    /* obsolete due-date messages (status moved on or due date changed) are cancelled */
    UPDATE n SET CancelledOn = GETDATE()
    FROM dbo.ICAR_Alarm_Notification n JOIN dbo.ICAR_Alarm_Record_V r ON r.ID = n.RecordID
    WHERE n.SentOn IS NULL AND n.CancelledOn IS NULL AND n.Code IN (N'N2', N'N3')
      AND (r.OverdueEligible = 0 OR n.EventKey NOT LIKE n.Code + N'|' + CAST(r.ID AS nvarchar(10)) + N'|' + ISNULL(CONVERT(nvarchar(10), r.DueDate, 120), N'') + N'%');

    INSERT @n
    SELECT N'N2|' + CAST(r.ID AS nvarchar(10)) + N'|' + CONVERT(nvarchar(10), r.DueDate, 120), N'N2', r.Site, r.ID, r.Owner, dbo.ICAR_Alarm_UserEmail(r.Owner), NULL,
           N'[' + r.PlantName + N' ICAR ' + r.IcarNo + N'] Due on ' + CONVERT(nvarchar(11), r.DueDate, 106),
           N'ICAR ' + r.IcarNo + N' (' + r.Alarm + N') is due on ' + CONVERT(nvarchar(11), r.DueDate, 106) + N'. Current status: ' + r.Status + N'. Link: ' + @link, @link
    FROM dbo.ICAR_Alarm_Record_V r
    WHERE r.OverdueEligible = 1 AND r.DueDate BETWEEN @today AND DATEADD(day, @rem, @today) AND (@Site IS NULL OR r.Site = @Site)
    UNION ALL
    SELECT N'N3|' + CAST(r.ID AS nvarchar(10)) + N'|' + CONVERT(nvarchar(10), r.DueDate, 120) + N'|w' + CAST((r.DaysOverdue - 1) / 7 AS nvarchar(5)), N'N3', r.Site, r.ID, r.Owner, dbo.ICAR_Alarm_UserEmail(r.Owner), dbo.ICAR_Alarm_RoleEmails(N'Champion', r.Site),
           N'[' + r.PlantName + N' ICAR ' + r.IcarNo + N'] OVERDUE since ' + CONVERT(nvarchar(11), r.DueDate, 106),
           N'ICAR ' + r.IcarNo + N' (' + r.Alarm + N') is overdue by ' + CAST(r.DaysOverdue AS nvarchar(10)) + N' day(s) (due ' + CONVERT(nvarchar(11), r.DueDate, 106) + N', status ' + r.Status + N'). Please update the status or agree a new due date with the AMS Champion. Link: ' + @link, @link
    FROM dbo.ICAR_Alarm_Record_V r
    WHERE r.Overdue = 1 AND (@Site IS NULL OR r.Site = @Site);

    /* N4: one escalation digest per site and week for actions overdue by more than EscalationDays */
    INSERT @n
    SELECT N'N4|' + s.Site + N'|' + CONVERT(nvarchar(10), DATEADD(day, -(DATEDIFF(day, '19000101', @today) % 7), @today), 120), N'N4', s.Site, NULL, NULL,
           dbo.ICAR_Alarm_RoleEmails(N'Manager', s.Site),
           ISNULL(dbo.ICAR_Alarm_RoleEmails(N'Champion', s.Site) + N'; ', N'') + ISNULL(STUFF((SELECT DISTINCT N'; ' + dbo.ICAR_Alarm_UserEmail(r.Owner) FROM dbo.ICAR_Alarm_Record_V r
                  WHERE r.Site = s.Site AND r.Overdue = 1 AND r.DaysOverdue > @esc AND r.Owner IS NOT NULL FOR XML PATH(''), TYPE).value('.', 'nvarchar(2000)'), 1, 2, N''), N''),
           N'[' + s.PlantName + N' ICAR] Escalation - ' + CAST(x.n AS nvarchar(10)) + N' overdue actions',
           N'The following ICAR actions are overdue by more than ' + CAST(@esc AS nvarchar(5)) + N' days:' + NCHAR(10) +
           STUFF((SELECT NCHAR(10) + N'  ' + r.IcarNo + N'  ' + r.Alarm + N'  owner ' + ISNULL(r.OwnerName, N'-') + N'  due ' + CONVERT(nvarchar(11), r.DueDate, 106) + N'  ' + r.Status
                  FROM dbo.ICAR_Alarm_Record_V r WHERE r.Site = s.Site AND r.Overdue = 1 AND r.DaysOverdue > @esc ORDER BY r.DueDate FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)'), 1, 1, N'')
           + NCHAR(10) + N'Link: ' + @opn, @opn
    FROM dbo.ICAR_Alarm_Site s
    CROSS APPLY (SELECT COUNT(*) AS n FROM dbo.ICAR_Alarm_Record_V r WHERE r.Site = s.Site AND r.Overdue = 1 AND r.DaysOverdue > @esc) x
    WHERE x.n > 0 AND s.Enabled = 1 AND (@Site IS NULL OR s.Site = @Site);

    INSERT dbo.ICAR_Alarm_Notification (EventKey, Code, Site, RecordID, ToUser, Recipients, Cc, Subject, Body, Link)
    SELECT n.EventKey, n.Code, n.Site, n.RecordID, n.ToUser, n.Recipients, n.Cc, n.Subject, n.Body, n.Link FROM @n n
    WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Notification x WHERE x.EventKey = n.EventKey);
    SET @Queued = @@ROWCOUNT;
END;
GO

/* ---------- 8. Monthly status (N7) ---------- */
IF OBJECT_ID('dbo.ICAR_Alarm_MonthlyRun','P') IS NULL EXEC('CREATE PROCEDURE dbo.ICAR_Alarm_MonthlyRun AS RETURN');
GO

ALTER PROCEDURE dbo.ICAR_Alarm_MonthlyRun @Site nvarchar(20) = NULL, @Queued int = NULL OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @m date = DATEADD(month, DATEDIFF(month, 0, GETDATE()) - 1, 0);   -- last month
    INSERT dbo.ICAR_Alarm_Notification (EventKey, Code, Site, RecordID, Recipients, Subject, Body)
    SELECT N'N7|' + s.Site + N'|' + CONVERT(nvarchar(7), @m, 120), N'N7', s.Site, NULL,
           dbo.ICAR_Alarm_RoleEmails(N'Reliability,ProcessSafety,Viewer', s.Site),
           N'[' + s.PlantName + N'] ICAR status - ' + DATENAME(month, @m) + N' ' + CAST(YEAR(@m) AS nvarchar(4)),
           N'Outstanding: ' + CAST(SUM(CASE WHEN r.IsOutstanding = 1 THEN 1 ELSE 0 END) AS nvarchar(10))
           + N', overdue: ' + CAST(SUM(r.Overdue) AS nvarchar(10))
           + N', closed in the month: ' + CAST(SUM(CASE WHEN r.ClosedOn >= @m AND r.ClosedOn < DATEADD(month, 1, @m) THEN 1 ELSE 0 END) AS nvarchar(10))
           + N', raised in the month: ' + CAST(SUM(CASE WHEN r.CreatedOn >= @m AND r.CreatedOn < DATEADD(month, 1, @m) THEN 1 ELSE 0 END) AS nvarchar(10))
           + N'. Link: ' + ISNULL(dbo.ICAR_Alarm_Cfg(N'PortalUrl'), N'')
    FROM dbo.ICAR_Alarm_Site s LEFT JOIN dbo.ICAR_Alarm_Record_V r ON r.Site = s.Site
    WHERE s.Enabled = 1 AND (@Site IS NULL OR s.Site = @Site)
      AND NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Notification n WHERE n.EventKey = N'N7|' + s.Site + N'|' + CONVERT(nvarchar(7), @m, 120))
    GROUP BY s.Site, s.PlantName;
    SET @Queued = @@ROWCOUNT;
END;
GO

/* ---------- 9. Sending (Database Mail; only when NotificationsEnabled = 1 and a profile is set) ---------- */
IF OBJECT_ID('dbo.ICAR_Alarm_SendMail','P') IS NULL EXEC('CREATE PROCEDURE dbo.ICAR_Alarm_SendMail AS RETURN');
GO

ALTER PROCEDURE dbo.ICAR_Alarm_SendMail @Sent int = NULL OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    SET @Sent = 0;
    DECLARE @profile sysname = NULLIF(dbo.ICAR_Alarm_Cfg(N'DbMailProfile'), N'');
    IF dbo.ICAR_Alarm_Cfg(N'NotificationsEnabled') <> N'1' OR @profile IS NULL OR ISNULL(dbo.ICAR_Alarm_Cfg(N'MailSender'), N'Scheduler') <> N'DatabaseMail' RETURN;
    DECLARE @id bigint, @to nvarchar(2000), @cc nvarchar(2000), @sub nvarchar(400), @body nvarchar(max);
    DECLARE c CURSOR LOCAL FAST_FORWARD FOR
        SELECT ID, Recipients, Cc, Subject, Body FROM dbo.ICAR_Alarm_Notification
        WHERE SentOn IS NULL AND CancelledOn IS NULL AND Attempts < 10 AND NULLIF(Recipients, N'') IS NOT NULL ORDER BY ID;
    OPEN c; FETCH NEXT FROM c INTO @id, @to, @cc, @sub, @body;
    WHILE @@FETCH_STATUS = 0
    BEGIN
        BEGIN TRY
            EXEC msdb.dbo.sp_send_dbmail @profile_name = @profile, @recipients = @to, @copy_recipients = @cc, @subject = @sub, @body = @body;
            UPDATE dbo.ICAR_Alarm_Notification SET SentOn = GETDATE(), Attempts = Attempts + 1, LastError = NULL WHERE ID = @id;
            SET @Sent += 1;
        END TRY
        BEGIN CATCH
            UPDATE dbo.ICAR_Alarm_Notification SET Attempts = Attempts + 1, LastError = ERROR_MESSAGE() WHERE ID = @id;
        END CATCH;
        FETCH NEXT FROM c INTO @id, @to, @cc, @sub, @body;
    END
    CLOSE c; DEALLOCATE c;
END;
GO

/* ---------- 10. Run requests: adding a row (from the page or a scheduler) runs it ---------- */
IF OBJECT_ID('dbo.ICAR_Alarm_Execute','P') IS NULL EXEC('CREATE PROCEDURE dbo.ICAR_Alarm_Execute AS RETURN');
GO

ALTER PROCEDURE dbo.ICAR_Alarm_Execute @RunID int
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @type nvarchar(20), @site nvarchar(20), @pe date, @actor nvarchar(256), @d int = 0, @o int = 0, @v int = 0, @q int = 0,
            @dd int, @oo int, @vv int, @qq int, @s nvarchar(20), @sent int;
    SELECT @type = RunType, @site = NULLIF(Site, N''), @pe = PeriodEnd, @actor = ISNULL(CreatedBy, N'Weekly run') FROM dbo.ICAR_Alarm_Run WHERE ID = @RunID;
    UPDATE dbo.ICAR_Alarm_Run SET StartedOn = GETDATE(), Status = N'Running' WHERE ID = @RunID;
    DECLARE sites CURSOR LOCAL FAST_FORWARD FOR SELECT Site FROM dbo.ICAR_Alarm_Site WHERE Enabled = 1 AND (@site IS NULL OR Site = @site) ORDER BY Ordering;
    OPEN sites; FETCH NEXT FROM sites INTO @s;
    WHILE @@FETCH_STATUS = 0
    BEGIN
        IF @type = N'Weekly'
        BEGIN
            EXEC dbo.ICAR_Alarm_WeeklyRun @Site = @s, @PeriodEnd = @pe, @Actor = @actor, @Drafts = @dd OUTPUT, @Observations = @oo OUTPUT, @Verifications = @vv OUTPUT;
            SELECT @d += ISNULL(@dd, 0), @o += ISNULL(@oo, 0), @v += ISNULL(@vv, 0);
        END
        IF @type IN (N'Daily', N'Weekly')
        BEGIN
            EXEC dbo.ICAR_Alarm_DailyRun @Site = @s, @Queued = @qq OUTPUT;
            SET @q += ISNULL(@qq, 0);
        END
        IF @type = N'Monthly'
        BEGIN
            EXEC dbo.ICAR_Alarm_MonthlyRun @Site = @s, @Queued = @qq OUTPUT;
            SET @q += ISNULL(@qq, 0);
        END
        FETCH NEXT FROM sites INTO @s;
    END
    CLOSE sites; DEALLOCATE sites;
    EXEC dbo.ICAR_Alarm_SendMail @Sent = @sent OUTPUT;
    UPDATE dbo.ICAR_Alarm_Run SET Status = N'Done', FinishedOn = GETDATE(), DraftsCreated = @d, Observations = @o, Verifications = @v, Notifications = @q,
           Message = @type + N' run for ' + ISNULL(@site, N'all sites') + CASE WHEN @type = N'Weekly' THEN N', week to ' + CONVERT(nvarchar(10), ISNULL(@pe, CAST(GETDATE() AS date)), 120) ELSE N'' END
                     + N': ' + CAST(@d AS nvarchar(10)) + N' draft(s), ' + CAST(@o AS nvarchar(10)) + N' observation(s), ' + CAST(@v AS nvarchar(10)) + N' verification(s), '
                     + CAST(@q AS nvarchar(10)) + N' notification(s) queued, ' + CAST(ISNULL(@sent, 0) AS nvarchar(10)) + N' e-mail(s) sent.'
    WHERE ID = @RunID;
END;
GO

IF OBJECT_ID('dbo.trg_ICAR_Alarm_Run','TR') IS NULL
    EXEC('CREATE TRIGGER dbo.trg_ICAR_Alarm_Run ON dbo.ICAR_Alarm_Run AFTER INSERT AS RETURN');
GO

ALTER TRIGGER dbo.trg_ICAR_Alarm_Run ON dbo.ICAR_Alarm_Run AFTER INSERT
AS
BEGIN
    SET NOCOUNT ON;
    IF TRIGGER_NESTLEVEL(@@PROCID) > 1 RETURN;
    DECLARE @bad nvarchar(400);
    SELECT TOP 1 @bad = N'ICAR run: RunType must be Weekly, Daily or Monthly (not "' + ISNULL(RunType, N'') + N'").' FROM inserted WHERE RunType NOT IN (N'Weekly', N'Daily', N'Monthly');
    IF @bad IS NOT NULL THROW 51040, @bad, 1;
    DECLARE @id int;
    DECLARE r CURSOR LOCAL FAST_FORWARD FOR SELECT ID FROM inserted ORDER BY ID;
    OPEN r; FETCH NEXT FROM r INTO @id;
    WHILE @@FETCH_STATUS = 0
    BEGIN
        EXEC dbo.ICAR_Alarm_Execute @RunID = @id;
        FETCH NEXT FROM r INTO @id;
    END
    CLOSE r; DEALLOCATE r;
END;
GO

/* ---------- 11. Dashboard views ---------- */
IF OBJECT_ID('dbo.ICAR_Alarm_WeekTrend_V','V') IS NULL EXEC('CREATE VIEW dbo.ICAR_Alarm_WeekTrend_V AS SELECT 1 AS x');
GO

ALTER VIEW dbo.ICAR_Alarm_WeekTrend_V
AS
/* per site and week (ending Sunday 00:00 -> label = the Monday the week started): raised, closed, outstanding at week end */
SELECT s.Site, w.WeekStart, CONVERT(nvarchar(6), w.WeekStart, 106) AS WeekLabel,
       (SELECT COUNT(*) FROM dbo.ICAR_Alarm_Record r WHERE r.Site = s.Site AND r.CreatedOn >= w.WeekStart AND r.CreatedOn < DATEADD(day, 7, w.WeekStart)) AS Raised,
       (SELECT COUNT(*) FROM dbo.ICAR_Alarm_Record r WHERE r.Site = s.Site AND r.ClosedOn >= w.WeekStart AND r.ClosedOn < DATEADD(day, 7, w.WeekStart)) AS Closed,
       (SELECT COUNT(*) FROM dbo.ICAR_Alarm_Record r WHERE r.Site = s.Site AND r.CreatedOn < DATEADD(day, 7, w.WeekStart)
               AND r.Status NOT IN (N'Rejected', N'Cancelled') AND (r.ClosedOn IS NULL OR r.ClosedOn >= DATEADD(day, 7, w.WeekStart))) AS Outstanding
FROM dbo.ICAR_Alarm_Site s
CROSS APPLY (SELECT TOP 12 DATEADD(week, -n.n, DATEADD(day, -(DATEDIFF(day, '19000101', GETDATE()) % 7), CAST(CAST(GETDATE() AS date) AS datetime))) AS WeekStart
             FROM (VALUES (0),(1),(2),(3),(4),(5),(6),(7),(8),(9),(10),(11)) n(n)) w;
GO

SET NOCOUNT ON;
IF COL_LENGTH('dbo.ICAR_Alarm_Record', 'OpenDecision') IS NULL
    ALTER TABLE dbo.ICAR_Alarm_Record ADD OpenDecision nvarchar(50) NOT NULL
        CONSTRAINT DF_ICAR_Alarm_Record_OpenDecision DEFAULT (N'Open') WITH VALUES;
IF COL_LENGTH('dbo.ICAR_Alarm_Record', 'RejectDecision') IS NULL
    ALTER TABLE dbo.ICAR_Alarm_Record ADD RejectDecision nvarchar(50) NOT NULL
        CONSTRAINT DF_ICAR_Alarm_Record_RejectDecision DEFAULT (N'Rejected') WITH VALUES;
IF COL_LENGTH('dbo.ICAR_Alarm_Record', 'AcceptDecision') IS NULL
    ALTER TABLE dbo.ICAR_Alarm_Record ADD AcceptDecision nvarchar(50) NOT NULL
        CONSTRAINT DF_ICAR_Alarm_Record_AcceptDecision DEFAULT (N'In progress') WITH VALUES;
IF COL_LENGTH('dbo.ICAR_Alarm_Record', 'OwnerRejectDecision') IS NULL
    ALTER TABLE dbo.ICAR_Alarm_Record ADD OwnerRejectDecision nvarchar(50) NOT NULL
        CONSTRAINT DF_ICAR_Alarm_Record_OwnerRejectDecision DEFAULT (N'Draft (back to Drafts page)') WITH VALUES;
GO

/* ICAR v6 database update + self-test  (2026-11-25)
   Run once in SSMS against the ICAR database (as a db_owner):
     ENG     AKL-SQL-P01  / Dimension_Simar
     Maaden  DC3-DBAS-LOBA / AIPortal
   1. Status boxes for the action forms (Open / Rejected / In progress / Draft) - read-only columns with defaults.
   2. Old test e-mails that have no real address are cancelled (the scheduler would only fail on them).
   3. dbo.ICAR_Alarm_SelfTest - runs the whole workflow (open, owner reject, re-open, accept, every stage, verify,
      close, ART reject, cancel, overdue + daily run, delete, every refusal) on throw-away records and removes them.
   4. Runs the self-test and shows the result (also kept in dbo.ICAR_Alarm_TestResult). */
SET NOCOUNT ON;
IF COL_LENGTH('dbo.ICAR_Alarm_Record', 'OpenDecision') IS NULL
    ALTER TABLE dbo.ICAR_Alarm_Record ADD OpenDecision nvarchar(50) NOT NULL
        CONSTRAINT DF_ICAR_Alarm_Record_OpenDecision DEFAULT (N'Open') WITH VALUES;
IF COL_LENGTH('dbo.ICAR_Alarm_Record', 'RejectDecision') IS NULL
    ALTER TABLE dbo.ICAR_Alarm_Record ADD RejectDecision nvarchar(50) NOT NULL
        CONSTRAINT DF_ICAR_Alarm_Record_RejectDecision DEFAULT (N'Rejected') WITH VALUES;
IF COL_LENGTH('dbo.ICAR_Alarm_Record', 'AcceptDecision') IS NULL
    ALTER TABLE dbo.ICAR_Alarm_Record ADD AcceptDecision nvarchar(50) NOT NULL
        CONSTRAINT DF_ICAR_Alarm_Record_AcceptDecision DEFAULT (N'In progress') WITH VALUES;
IF COL_LENGTH('dbo.ICAR_Alarm_Record', 'OwnerRejectDecision') IS NULL
    ALTER TABLE dbo.ICAR_Alarm_Record ADD OwnerRejectDecision nvarchar(50) NOT NULL
        CONSTRAINT DF_ICAR_Alarm_Record_OwnerRejectDecision DEFAULT (N'Draft (back to Drafts page)') WITH VALUES;
GO

/* ICAR v7 - simple Owner page: the forms' Action dropdown moves Status one step at a time  (2026-11-26)
   Run with Run-ICAR-v7-Update.ps1 (or in SSMS as db_owner):  ENG AKL-SQL-P01 / Dimension_Simar,  Maaden DC3-DBAS-LOBA / AIPortal
   1. StageAction  - the forms' "Action" dropdown: Save only / Move to next stage / Send back to In progress (cleared after every save)
   2. NextStage    - read-only: the one step the ICAR can go to next
                     Open -> In progress -> Awaiting MOC (ACR via MOC only) -> Implemented -> Verified -> Closed
   3. trg_ICAR_Alarm_Record_Stage - moves Status exactly one step; the existing trigger then checks the move (required fields,
      workflow order, e-mails, audit). Status is never typed on the owner / champion forms. The owner's comment ("What I did")
      is written to the action log automatically.
   4. Owner e-mail (N1) text: record the action + Move to next stage (no more accept / reject).
   5. Self-test extended (150 steps) and run. Safe to run more than once. */
SET NOCOUNT ON;
IF COL_LENGTH('dbo.ICAR_Alarm_Record', 'StageAction') IS NULL
    ALTER TABLE dbo.ICAR_Alarm_Record ADD StageAction nvarchar(50) NULL;
IF COL_LENGTH('dbo.ICAR_Alarm_Record', 'NextStage') IS NULL
    ALTER TABLE dbo.ICAR_Alarm_Record ADD NextStage AS (CAST(CASE Status
        WHEN N'Open' THEN N'In progress'
        WHEN N'In progress' THEN CASE WHEN ActionType = N'ACR via MOC' THEN N'Awaiting MOC' ELSE N'Implemented' END
        WHEN N'Awaiting MOC' THEN N'Implemented'
        WHEN N'Implemented' THEN N'Verified'
        WHEN N'Verified' THEN N'Closed'
        ELSE N'' END AS nvarchar(30)));
GO

ALTER TRIGGER dbo.trg_ICAR_Alarm_Record ON dbo.ICAR_Alarm_Record AFTER INSERT, UPDATE
AS
BEGIN
    SET NOCOUNT ON;
    IF TRIGGER_NESTLEVEL(@@PROCID) > 1 RETURN;
    IF NOT EXISTS (SELECT 1 FROM inserted) RETURN;
    DECLARE @isInsert bit = CASE WHEN EXISTS (SELECT 1 FROM deleted) THEN 0 ELSE 1 END;
    DECLARE @msg nvarchar(2000), @now datetime = GETDATE(), @today date = CAST(GETDATE() AS date);

    /* a. basic checks */
    SELECT TOP 1 @msg = N'ICAR: site "' + ISNULL(i.Site, N'') + N'" is not set up in ICAR_Alarm_Site.'
    FROM inserted i WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Site s WHERE s.Site = i.Site);
    IF @msg IS NOT NULL THROW 51001, @msg, 1;
    SELECT TOP 1 @msg = N'ICAR: "' + ISNULL(i.Status, N'') + N'" is not an ICAR status. Use one of: Draft, Open, In progress, Awaiting MOC, Implemented, Verified, Closed, Cancelled, Rejected (Overdue is a flag, not a status).'
    FROM inserted i WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Status s WHERE s.Status = i.Status);
    IF @msg IS NOT NULL THROW 51002, @msg, 1;
    SELECT TOP 1 @msg = N'ICAR: classification "' + i.Classification + N'" is not in the classification list.'
    FROM inserted i WHERE i.Classification IS NOT NULL AND NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Classification c WHERE c.Classification = i.Classification);
    IF @msg IS NOT NULL THROW 51003, @msg, 1;
    SELECT TOP 1 @msg = N'ICAR: the PI tag is mandatory.' FROM inserted i WHERE NULLIF(LTRIM(i.PITag), N'') IS NULL;
    IF @msg IS NOT NULL THROW 51004, @msg, 1;
    IF @isInsert = 1
    BEGIN
        SELECT TOP 1 @msg = N'ICAR: a new ICAR starts as Draft (or Open when everything for Open is filled in), not "' + i.Status + N'".'
        FROM inserted i WHERE i.Status NOT IN (N'Draft', N'Open');
        IF @msg IS NOT NULL THROW 51005, @msg, 1;
    END
    ELSE
    BEGIN
        /* final records can't be edited (comments only) */
        SELECT TOP 1 @msg = N'ICAR ' + ISNULL(d.IcarNo, CAST(d.ID AS nvarchar(10))) + N' is ' + d.Status + N' and can''t be changed any more (comments only). To reopen a closed ICAR create a new one and put this one''s ID in Previous ICAR.'
        FROM inserted i JOIN deleted d ON d.ID = i.ID JOIN dbo.ICAR_Alarm_Status ds ON ds.Status = d.Status
        WHERE ds.IsFinal = 1 AND (
              i.Status <> d.Status OR ISNULL(i.Site, N'') <> ISNULL(d.Site, N'') OR ISNULL(i.PITag, N'') <> ISNULL(d.PITag, N'')
           OR ISNULL(i.AlarmCondition, N'') <> ISNULL(d.AlarmCondition, N'') OR ISNULL(i.Classification, N'') <> ISNULL(d.Classification, N'')
           OR ISNULL(i.ActionText, N'') <> ISNULL(d.ActionText, N'') OR ISNULL(i.Owner, N'') <> ISNULL(d.Owner, N'')
           OR ISNULL(i.DueDate, '19000101') <> ISNULL(d.DueDate, '19000101') OR ISNULL(i.Reason, N'') <> ISNULL(d.Reason, N'')
           OR ISNULL(i.VerificationResult, N'') <> ISNULL(d.VerificationResult, N'') OR ISNULL(i.WRNo, N'') <> ISNULL(d.WRNo, N'')
           OR ISNULL(i.ACRNo, N'') <> ISNULL(d.ACRNo, N'') OR ISNULL(i.MOCNo, N'') <> ISNULL(d.MOCNo, N'') OR ISNULL(i.MADBUpdated, 0) <> ISNULL(d.MADBUpdated, 0));
        IF @msg IS NOT NULL THROW 51006, @msg, 1;
        SELECT TOP 1 @msg = N'ICAR ' + ISNULL(d.IcarNo, CAST(d.ID AS nvarchar(10))) + N': the ICAR number can''t be changed.'
        FROM inserted i JOIN deleted d ON d.ID = i.ID WHERE ISNULL(i.IcarNo, N'') <> ISNULL(d.IcarNo, N'') AND d.IcarNo IS NOT NULL;
        IF @msg IS NOT NULL THROW 51007, @msg, 1;
        /* status moves must follow the workflow (tab 2) */
        SELECT TOP 1 @msg = N'ICAR ' + ISNULL(d.IcarNo, CAST(d.ID AS nvarchar(10))) + N': ' + d.Status + N' -> ' + i.Status + N' is not allowed. Allowed next: '
             + ISNULL(STUFF((SELECT N', ' + t.ToStatus FROM dbo.ICAR_Alarm_Transition t WHERE t.FromStatus = d.Status FOR XML PATH(''), TYPE).value('.', 'nvarchar(400)'), 1, 2, N''), N'none (final)') + N'.'
        FROM inserted i JOIN deleted d ON d.ID = i.ID
        WHERE i.Status <> d.Status AND NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Transition t WHERE t.FromStatus = d.Status AND t.ToStatus = i.Status);
        IF @msg IS NOT NULL THROW 51008, @msg, 1;
        /* the owner rejecting an Open ICAR must say why (it goes back to the Drafts page) */
        SELECT TOP 1 @msg = N'ICAR ' + ISNULL(d.IcarNo, CAST(d.ID AS nvarchar(10))) + N': to reject the task give the reason (owner comment).'
        FROM inserted i JOIN deleted d ON d.ID = i.ID
        WHERE d.Status = N'Open' AND i.Status = N'Draft' AND (NULLIF(LTRIM(i.OwnerComment), N'') IS NULL OR ISNULL(i.OwnerComment, N'') = ISNULL(d.OwnerComment, N'') AND d.OwnerResponse = N'Rejected');
        IF @msg IS NOT NULL THROW 51011, @msg, 1;
        /* Verification is a manager decision. An assigned owner can close a verified ICAR. */
        SELECT TOP 1 @msg = N'ICAR ' + ISNULL(d.IcarNo, CAST(d.ID AS nvarchar(10)))
             + N': verification requires an ICAR Manager, Champion, or Administrator. The assigned owner may close after verification.'
        FROM inserted i JOIN deleted d ON d.ID = i.ID
        WHERE i.Status <> d.Status AND i.Status IN (N'Verified', N'Closed')
          AND NOT (i.Status = N'Closed' AND d.Status = N'Verified'
                   AND ISNULL(dbo.ICAR_Alarm_UserKey(i.ModifiedBy), N'') <> N''
                   AND ISNULL(dbo.ICAR_Alarm_UserKey(i.ModifiedBy), N'') = ISNULL(dbo.ICAR_Alarm_UserKey(d.Owner), N''))
          AND NOT EXISTS (
              SELECT 1 FROM dbo.ICAR_Alarm_UserRole u
              WHERE dbo.ICAR_Alarm_UserKey(u.Username) = dbo.ICAR_Alarm_UserKey(i.ModifiedBy)
                AND u.Enabled = 1 AND (u.Site IS NULL OR u.Site = i.Site)
                AND u.Role IN (N'Manager', N'Champion', N'Administrator'));
        IF @msg IS NOT NULL THROW 51009, @msg, 1;

        /* Other transitions retain the configured role rules. */
        IF dbo.ICAR_Alarm_Cfg(N'EnforceRoles') = N'1'
        BEGIN
            SELECT TOP 1 @msg = N'ICAR ' + ISNULL(d.IcarNo, CAST(d.ID AS nvarchar(10))) + N': ' + ISNULL(i.ModifiedBy, N'(unknown user)') + N' may not move it ' + d.Status + N' -> ' + i.Status + N' (allowed: ' + t.Roles + N').'
            FROM inserted i JOIN deleted d ON d.ID = i.ID
            JOIN dbo.ICAR_Alarm_Transition t ON t.FromStatus = d.Status AND t.ToStatus = i.Status
            WHERE i.Status <> d.Status AND i.Status NOT IN (N'Verified', N'Closed')
              AND NOT (N',' + t.Roles + N',' LIKE N'%,Owner,%' AND i.ModifiedBy IS NOT NULL AND dbo.ICAR_Alarm_UserKey(i.ModifiedBy) = dbo.ICAR_Alarm_UserKey(d.Owner))
              AND NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_UserRole u WHERE dbo.ICAR_Alarm_UserKey(u.Username) = dbo.ICAR_Alarm_UserKey(i.ModifiedBy) AND u.Enabled = 1 AND (u.Site IS NULL OR u.Site = i.Site)
                              AND (u.Role = N'Administrator' OR N',' + t.Roles + N',' LIKE N'%,' + u.Role + N',%'));
            IF @msg IS NOT NULL THROW 51009, @msg, 1;
        END
    END

    /* b. defaults from the classification (route, action type, owner role, verification, due date) */
    UPDATE r SET
        ChangeRoute           = ISNULL(NULLIF(r.ChangeRoute, N''), c.ChangeRoute),
        ActionType            = ISNULL(NULLIF(r.ActionType, N''), c.ActionType),
        OwnerRole             = ISNULL(NULLIF(r.OwnerRole, N''), c.OwnerRole),
        VerificationCriterion = ISNULL(NULLIF(r.VerificationCriterion, N''), c.Verification),
        DueDate               = CASE WHEN r.DueDate IS NULL AND r.Status <> N'Draft' AND st.IsFinal = 0 AND c.DueDays IS NOT NULL THEN DATEADD(day, c.DueDays, @today) ELSE r.DueDate END
    FROM dbo.ICAR_Alarm_Record r
    JOIN inserted i ON i.ID = r.ID
    JOIN dbo.ICAR_Alarm_Status st ON st.Status = r.Status
    JOIN dbo.ICAR_Alarm_Classification c ON c.Classification = r.Classification
    WHERE (r.ChangeRoute IS NULL OR r.ActionType IS NULL OR r.OwnerRole IS NULL OR r.VerificationCriterion IS NULL OR r.DueDate IS NULL);

    /* c. gates: everything the target status needs (same rules the pages show) */
    SELECT TOP 1 @msg = N'ICAR ' + ISNULL(r.IcarNo, N'(new)') + N' can''t be ' + r.Status + N' yet - missing: ' + m.Missing + N'.'
    FROM inserted i
    LEFT JOIN deleted d ON d.ID = i.ID
    JOIN dbo.ICAR_Alarm_Record r ON r.ID = i.ID
    CROSS APPLY dbo.ICAR_Alarm_Missing(r.ID, r.Status) m
    WHERE (d.ID IS NULL OR d.Status <> i.Status) AND r.Status <> N'Draft' AND m.Missing <> N''
      AND NOT (ISNULL(d.Status, N'') = N'Verified' AND i.Status = N'Closed')
      AND NOT (ISNULL(d.Status, N'') = N'Implemented' AND i.Status = N'Verified'
               AND ISNULL(i.StageAction, N'') IN (N'Verify ICAR', N'Verify and close ICAR')
               AND TRIGGER_NESTLEVEL(OBJECT_ID(N'dbo.trg_ICAR_Alarm_Record_Stage'), N'AFTER', N'DML') > 0);
    IF @msg IS NOT NULL THROW 51010, @msg, 1;

    /* d. ICAR number ICAR-<site>-YYYY-nnnn */
    IF EXISTS (SELECT 1 FROM inserted WHERE IcarNo IS NULL)
    BEGIN
        DECLARE @num TABLE (ID int, Site nvarchar(20), Yr int, rn int);
        INSERT @num SELECT i.ID, i.Site, YEAR(ISNULL(i.CreatedOn, @now)), ROW_NUMBER() OVER (PARTITION BY i.Site, YEAR(ISNULL(i.CreatedOn, @now)) ORDER BY i.ID)
        FROM inserted i WHERE i.IcarNo IS NULL;
        INSERT dbo.ICAR_Alarm_Counter (Site, Yr, LastNo)
        SELECT DISTINCT n.Site, n.Yr, 0 FROM @num n
        WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Counter c WITH (UPDLOCK, HOLDLOCK) WHERE c.Site = n.Site AND c.Yr = n.Yr);
        DECLARE @base TABLE (Site nvarchar(20), Yr int, BaseNo int);
        UPDATE c SET LastNo = c.LastNo + k.cnt
        OUTPUT inserted.Site, inserted.Yr, deleted.LastNo INTO @base
        FROM dbo.ICAR_Alarm_Counter c WITH (UPDLOCK, HOLDLOCK)
        JOIN (SELECT Site, Yr, COUNT(*) AS cnt FROM @num GROUP BY Site, Yr) k ON k.Site = c.Site AND k.Yr = c.Yr;
        UPDATE r SET IcarNo = s.NumberPrefix + N'-' + CAST(n.Yr AS nvarchar(4)) + N'-' + RIGHT(N'000' + CAST(b.BaseNo + n.rn AS nvarchar(10)), CASE WHEN b.BaseNo + n.rn > 9999 THEN 5 ELSE 4 END)
        FROM dbo.ICAR_Alarm_Record r JOIN @num n ON n.ID = r.ID JOIN @base b ON b.Site = n.Site AND b.Yr = n.Yr JOIN dbo.ICAR_Alarm_Site s ON s.Site = n.Site;
    END

    /* e. workflow timestamps */
    UPDATE r SET
        StatusChangedOn = @now,
        OpenedOn        = CASE WHEN r.Status = N'Open' AND r.OpenedOn IS NULL THEN @now ELSE r.OpenedOn END,
        ImplementedOn   = CASE WHEN r.Status = N'Implemented' THEN @now WHEN r.Status IN (N'In progress', N'Awaiting MOC') THEN NULL ELSE r.ImplementedOn END,
        VerifiedOn      = CASE WHEN r.Status = N'Verified' THEN @now WHEN r.Status IN (N'In progress', N'Awaiting MOC', N'Implemented') THEN NULL ELSE r.VerifiedOn END,
        ClosedOn        = CASE WHEN r.Status = N'Closed' THEN @now ELSE r.ClosedOn END,
        OwnerResponse   = CASE WHEN d.Status = N'Open' AND r.Status = N'Draft' THEN N'Rejected'
                               WHEN d.Status = N'Open' AND r.Status = N'In progress' THEN N'Accepted'
                               WHEN r.Status = N'Open' THEN NULL ELSE r.OwnerResponse END,
        OwnerResponseOn = CASE WHEN d.Status = N'Open' AND r.Status IN (N'Draft', N'In progress') THEN @now WHEN r.Status = N'Open' THEN NULL ELSE r.OwnerResponseOn END,
        ModifiedOn      = ISNULL(r.ModifiedOn, @now),
        CreatedOn       = ISNULL(r.CreatedOn, @now),
        Source          = ISNULL(r.Source, N'Manual'),
        MADBUpdated     = ISNULL(r.MADBUpdated, 0)
    FROM dbo.ICAR_Alarm_Record r JOIN inserted i ON i.ID = r.ID LEFT JOIN deleted d ON d.ID = i.ID
    WHERE d.ID IS NULL OR d.Status <> i.Status;

    /* f. audit trail (FDR-037) */
    INSERT dbo.ICAR_Alarm_Event (RecordID, EventOn, Actor, EventType, FromValue, ToValue, Note)
    SELECT i.ID, @now, ISNULL(i.CreatedBy, i.ModifiedBy), N'Created', NULL, i.Status, N'Source: ' + ISNULL(i.Source, N'Manual') + ISNULL(N'; ' + i.Finding, N'')
    FROM inserted i LEFT JOIN deleted d ON d.ID = i.ID WHERE d.ID IS NULL
    UNION ALL
    SELECT i.ID, @now, i.ModifiedBy, N'Status', d.Status, i.Status,
           CASE WHEN d.Status = N'Open' AND i.Status = N'Draft' THEN N'Rejected by owner ' + ISNULL(d.Owner, N'') + N': ' + ISNULL(i.OwnerComment, N'')
                WHEN d.Status = N'Open' AND i.Status = N'In progress' THEN N'Accepted by owner' + ISNULL(N': ' + NULLIF(LTRIM(i.OwnerComment), N''), N'')
                WHEN i.Status IN (N'Rejected', N'Cancelled') THEN N'Reason: ' + ISNULL(i.Reason, N'')
                WHEN i.Status = N'Verified' AND i.StageAction IN (N'Verify ICAR', N'Verify and close ICAR')
                    THEN N'Manager verified' + ISNULL(N': ' + NULLIF(LTRIM(i.VerificationResult), N''), N'')
                WHEN i.Status = N'Closed' THEN N'Closed after verification' + ISNULL(N': ' + NULLIF(LTRIM(i.VerificationResult), N''), N'')
                WHEN i.Status = N'Verified' THEN N'Evidence: ' + ISNULL(i.VerificationResult, N'(weekly reports)')
                WHEN i.Status = N'Implemented' THEN N'WR ' + ISNULL(i.WRNo, N'-') + N' / ACR ' + ISNULL(i.ACRNo, N'-') + N' / MOC ' + ISNULL(i.MOCNo, N'-') END
    FROM inserted i JOIN deleted d ON d.ID = i.ID WHERE i.Status <> d.Status
    UNION ALL
    SELECT i.ID, @now, i.ModifiedBy, N'Owner', d.Owner, i.Owner, NULL
    FROM inserted i JOIN deleted d ON d.ID = i.ID WHERE ISNULL(i.Owner, N'') <> ISNULL(d.Owner, N'')
    UNION ALL
    SELECT r.ID, @now, i.ModifiedBy, N'Due date', CONVERT(nvarchar(10), d.DueDate, 120), CONVERT(nvarchar(10), r.DueDate, 120), NULL
    FROM inserted i JOIN deleted d ON d.ID = i.ID JOIN dbo.ICAR_Alarm_Record r ON r.ID = i.ID
    WHERE ISNULL(r.DueDate, '19000101') <> ISNULL(d.DueDate, '19000101')
    UNION ALL
    SELECT i.ID, @now, i.ModifiedBy, N'Classification', d.Classification, i.Classification, NULL
    FROM inserted i JOIN deleted d ON d.ID = i.ID WHERE ISNULL(i.Classification, N'') <> ISNULL(d.Classification, N'')
    UNION ALL
    SELECT i.ID, @now, i.ModifiedBy, N'MADB updated', CASE ISNULL(d.MADBUpdated, 0) WHEN 1 THEN N'Yes' ELSE N'No' END, CASE ISNULL(i.MADBUpdated, 0) WHEN 1 THEN N'Yes' ELSE N'No' END, NULL
    FROM inserted i JOIN deleted d ON d.ID = i.ID WHERE ISNULL(i.MADBUpdated, 0) <> ISNULL(d.MADBUpdated, 0);

    /* g. notifications (queued; sent by the scheduler task / ICAR_Alarm_SendMail) */
    DECLARE @own nvarchar(1000) = ISNULL(NULLIF(dbo.ICAR_Alarm_Cfg(N'OwnerPageUrl'), N''), ISNULL(dbo.ICAR_Alarm_Cfg(N'PortalUrl'), N'')),
            @drf nvarchar(1000) = ISNULL(NULLIF(dbo.ICAR_Alarm_Cfg(N'DraftsPageUrl'), N''), ISNULL(dbo.ICAR_Alarm_Cfg(N'PortalUrl'), N'')),
            @opn nvarchar(1000) = ISNULL(NULLIF(dbo.ICAR_Alarm_Cfg(N'OpenTasksPageUrl'), N''), ISNULL(dbo.ICAR_Alarm_Cfg(N'PortalUrl'), N''));
    ;WITH ch AS (
        SELECT r.*, s.PlantName, CASE WHEN d.ID IS NULL THEN NULL ELSE d.Status END AS OldStatus, d.Owner AS OldOwner
        FROM inserted i JOIN dbo.ICAR_Alarm_Record r ON r.ID = i.ID JOIN dbo.ICAR_Alarm_Site s ON s.Site = r.Site
        LEFT JOIN deleted d ON d.ID = i.ID),
    q AS (
        SELECT ch.*, N'N1' AS Code, N'N1|' + CAST(ch.ID AS nvarchar(10)) + N'|' + ISNULL(ch.Owner, N'') + N'|' + CONVERT(nvarchar(23), @now, 121) AS EventKey
        FROM ch WHERE ch.Owner IS NOT NULL
          AND (   (ch.Status = N'Open' AND (ISNULL(ch.OldStatus, N'Draft') = N'Draft' OR ISNULL(ch.OldOwner, N'') <> ch.Owner))
               OR (ch.Status IN (N'In progress', N'Awaiting MOC') AND ch.OldStatus IS NOT NULL AND ISNULL(ch.OldOwner, N'') <> ch.Owner))   /* re-assigned while being worked on */
        UNION ALL
        SELECT ch.*, N'N1R', N'N1R|' + CAST(ch.ID AS nvarchar(10)) + N'|' + CONVERT(nvarchar(23), @now, 121) FROM ch WHERE ch.Status = N'Draft' AND ch.OldStatus = N'Open'
        UNION ALL
        SELECT ch.*, N'N5', N'N5|' + CAST(ch.ID AS nvarchar(10)) + N'|' + ISNULL(CONVERT(nvarchar(19), ch.ImplementedOn, 120), N'') FROM ch WHERE ch.Status = N'Implemented' AND ISNULL(ch.OldStatus, N'') <> N'Implemented'
        UNION ALL
        SELECT ch.*, N'N6', N'N6|' + CAST(ch.ID AS nvarchar(10)) FROM ch WHERE ch.Status = N'Closed' AND ISNULL(ch.OldStatus, N'') <> N'Closed')
    INSERT dbo.ICAR_Alarm_Notification (EventKey, Code, Site, RecordID, ToUser, Recipients, Cc, Subject, Body, Link)
    SELECT q.EventKey, q.Code, q.Site, q.ID,
           CASE WHEN q.Code IN (N'N1', N'N6') THEN q.Owner END,
           CASE WHEN q.Code IN (N'N1', N'N6') THEN dbo.ICAR_Alarm_UserEmail(q.Owner) ELSE dbo.ICAR_Alarm_RoleEmails(N'Champion', q.Site) END,
           CASE WHEN q.Code IN (N'N1', N'N6') THEN dbo.ICAR_Alarm_RoleEmails(N'Champion', q.Site) WHEN q.Code = N'N1R' THEN dbo.ICAR_Alarm_RoleEmails(N'ART', q.Site) END,
           N'[' + q.PlantName + N' ICAR ' + q.IcarNo + N'] ' +
           CASE q.Code WHEN N'N1' THEN N'Action assigned: ' + q.PITag + N' ' + ISNULL(q.AlarmCondition, N'')
                       WHEN N'N1R' THEN N'Rejected by the owner - re-assign: ' + q.PITag + N' ' + ISNULL(q.AlarmCondition, N'')
                       WHEN N'N5' THEN N'Implemented - verify' ELSE N'Closed' END,
           CASE q.Code
             WHEN N'N1' THEN N'Dear ' + dbo.ICAR_Alarm_UserName(q.Owner) + N',' + NCHAR(10) + NCHAR(10) +
                             N'You have been assigned ICAR ' + q.IcarNo + N': ' + ISNULL(q.ActionText, N'') + NCHAR(10) +
                             N'Alarm: ' + q.PITag + N' ' + ISNULL(q.AlarmCondition, N'') + N' - ' + ISNULL(q.Description, N'') + NCHAR(10) +
                             N'Classification: ' + ISNULL(q.Classification, N'') + N'. Action type: ' + ISNULL(q.ActionType, N'') + N'. Due: ' + ISNULL(CONVERT(nvarchar(11), q.DueDate, 106), N'-') + N'.' + NCHAR(10) + NCHAR(10) +
                             N'Please record your action on your ICAR Owner page: click the pencil, fill in the WR / ACR / MOC reference and choose Action = Move to next stage each time a stage is done:' + NCHAR(10) + @own
             WHEN N'N1R' THEN N'ICAR ' + q.IcarNo + N' (' + q.PITag + N' ' + ISNULL(q.AlarmCondition, N'') + N') was rejected by the owner ' + ISNULL(dbo.ICAR_Alarm_UserName(q.OldOwner), N'') + N'.' + NCHAR(10) +
                             N'Reason: ' + ISNULL(q.OwnerComment, N'') + NCHAR(10) + N'It is back on the ICAR Drafts page to re-assign or reject: ' + @drf
             WHEN N'N5' THEN N'ICAR ' + q.IcarNo + N' was implemented (WR ' + ISNULL(q.WRNo, N'-') + N' / ACR ' + ISNULL(q.ACRNo, N'-') + N' / MOC ' + ISNULL(q.MOCNo, N'-') + N').' + NCHAR(10) +
                             N'Verify on the next weekly report: ' + ISNULL(q.VerificationCriterion, N'') + NCHAR(10) + N'Link: ' + @opn
             ELSE N'ICAR ' + q.IcarNo + N' (' + q.PITag + N' ' + ISNULL(q.AlarmCondition, N'') + N') is closed. Thank you.' END,
           CASE q.Code WHEN N'N1' THEN @own WHEN N'N1R' THEN @drf WHEN N'N5' THEN @opn ELSE @own END
    FROM q
    WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Notification n WHERE n.EventKey = q.EventKey);
END;
GO

BEGIN TRY EXEC sp_refreshview N'dbo.ICAR_Alarm_Record_V'; END TRY BEGIN CATCH END CATCH;
GO

SET NOCOUNT ON;
IF COL_LENGTH('dbo.ICAR_Alarm_Record', 'StageAction') IS NULL
    ALTER TABLE dbo.ICAR_Alarm_Record ADD StageAction nvarchar(50) NULL;
IF COL_LENGTH('dbo.ICAR_Alarm_Record', 'NextStage') IS NULL
    ALTER TABLE dbo.ICAR_Alarm_Record ADD NextStage AS (CAST(CASE Status
        WHEN N'Open' THEN N'In progress'
        WHEN N'In progress' THEN CASE WHEN ActionType = N'ACR via MOC' THEN N'Awaiting MOC' ELSE N'Implemented' END
        WHEN N'Awaiting MOC' THEN N'Implemented'
        WHEN N'Implemented' THEN N'Verified'
        WHEN N'Verified' THEN N'Closed'
        ELSE N'' END AS nvarchar(30)));
GO

IF OBJECT_ID('dbo.trg_ICAR_Alarm_Record_Stage','TR') IS NULL
    EXEC('CREATE TRIGGER dbo.trg_ICAR_Alarm_Record_Stage ON dbo.ICAR_Alarm_Record AFTER INSERT, UPDATE AS RETURN');
GO

ALTER TRIGGER dbo.trg_ICAR_Alarm_Record_Stage ON dbo.ICAR_Alarm_Record AFTER INSERT, UPDATE
AS
BEGIN
    /* The pages' Action dropdown. Status is moved here; trg_ICAR_Alarm_Record then checks the move. */
    SET NOCOUNT ON;
    IF TRIGGER_NESTLEVEL() > 1 RETURN;   /* ignore the UPDATEs the main trigger makes itself (ICAR no., dates) */
    IF NOT EXISTS (SELECT 1 FROM inserted) RETURN;
    DECLARE @msg nvarchar(2000);
    /* a new ICAR always starts as Draft: an Action picked in the + form is just cleared */
    IF NOT EXISTS (SELECT 1 FROM deleted)
    BEGIN
        UPDATE r SET StageAction = NULL FROM dbo.ICAR_Alarm_Record r JOIN inserted i ON i.ID = r.ID WHERE i.StageAction IS NOT NULL;
        RETURN;
    END
    /* Keep the note in history, then clear its entry field at the end of a successful save. */
    DECLARE @logged TABLE (RecordID int PRIMARY KEY);
    INSERT dbo.ICAR_Alarm_Note (RecordID, NoteType, Note, Reference, CreatedBy)
    OUTPUT inserted.RecordID INTO @logged (RecordID)
    SELECT i.ID, N'Progress update', i.OwnerComment,
           NULLIF(ISNULL(N'WR ' + NULLIF(i.WRNo, N''), N'') + ISNULL(N' / ACR ' + NULLIF(i.ACRNo, N''), N'') + ISNULL(N' / MOC ' + NULLIF(i.MOCNo, N''), N''), N''),
           i.ModifiedBy
    FROM inserted i JOIN deleted d ON d.ID = i.ID
    WHERE NULLIF(LTRIM(i.OwnerComment), N'') IS NOT NULL AND ISNULL(i.OwnerComment, N'') <> ISNULL(d.OwnerComment, N'') AND i.Status = d.Status;
    IF NOT EXISTS (SELECT 1 FROM inserted WHERE StageAction IS NOT NULL) AND NOT EXISTS (SELECT 1 FROM @logged) RETURN;
    SELECT TOP 1 @msg = N'ICAR ' + ISNULL(i.IcarNo, N'') + N': unrecognized action "' + i.StageAction + N'".'
    FROM inserted i WHERE i.StageAction NOT IN (N'Save only', N'Open ICAR', N'Reject ICAR', N'Move to next stage',
          N'Send back to In progress', N'Cancel ICAR', N'Verify ICAR', N'Close verified ICAR', N'Verify and close ICAR');
    IF @msg IS NOT NULL THROW 51020, @msg, 1;
    SELECT TOP 1 @msg = N'ICAR ' + ISNULL(i.IcarNo, N'') + N': just choose the Action - Status is moved for you (don''t change Status and the Action together).'
    FROM inserted i JOIN deleted d ON d.ID = i.ID WHERE i.StageAction IS NOT NULL AND i.Status <> d.Status;
    IF @msg IS NOT NULL THROW 51021, @msg, 1;
    SELECT TOP 1 @msg = N'ICAR ' + ISNULL(i.IcarNo, N'') + N' is ' + i.Status + N' - there is no next stage'
         + CASE WHEN i.Status = N'Draft' THEN N' (a draft is opened with Action = Open ICAR).' ELSE N'.' END
    FROM inserted i WHERE i.StageAction = N'Move to next stage' AND ISNULL(i.NextStage, N'') = N'';
    IF @msg IS NOT NULL THROW 51022, @msg, 1;
    SELECT TOP 1 @msg = N'ICAR ' + ISNULL(i.IcarNo, N'') + N' is ' + i.Status + N' - Open ICAR and Reject ICAR are for drafts only.'
    FROM inserted i WHERE i.StageAction IN (N'Open ICAR', N'Reject ICAR') AND i.Status <> N'Draft';
    IF @msg IS NOT NULL THROW 51023, @msg, 1;
    SELECT TOP 1 @msg = N'ICAR ' + ISNULL(i.IcarNo, N'') + N': the selected action cannot run from ' + i.Status
         + N'. Refresh the record and choose the action for its current stage.'
    FROM inserted i
    WHERE (i.StageAction IN (N'Verify ICAR', N'Verify and close ICAR') AND i.Status <> N'Implemented')
       OR (i.StageAction = N'Close verified ICAR' AND i.Status <> N'Verified');
    IF @msg IS NOT NULL THROW 51024, @msg, 1;

    /* The main trigger authorizes each step and records the two status events, including on combined saves. */
    UPDATE r SET Status = N'Verified'
    FROM dbo.ICAR_Alarm_Record r JOIN inserted i ON i.ID = r.ID
    WHERE i.StageAction IN (N'Verify ICAR', N'Verify and close ICAR');

    UPDATE r SET Status = N'Closed'
    FROM dbo.ICAR_Alarm_Record r JOIN inserted i ON i.ID = r.ID
    WHERE i.StageAction IN (N'Close verified ICAR', N'Verify and close ICAR');

    UPDATE r SET Status = CASE i.StageAction WHEN N'Move to next stage' THEN i.NextStage
                                             WHEN N'Send back to In progress' THEN N'In progress'
                                             WHEN N'Open ICAR' THEN N'Open'
                                             WHEN N'Reject ICAR' THEN N'Rejected'
                                             WHEN N'Cancel ICAR' THEN N'Cancelled'
                                             ELSE r.Status END,
                 StageAction = NULL
    FROM dbo.ICAR_Alarm_Record r JOIN inserted i ON i.ID = r.ID
    WHERE i.StageAction IS NOT NULL;

    UPDATE r SET OwnerComment = NULL
    FROM dbo.ICAR_Alarm_Record r JOIN @logged logged ON logged.RecordID = r.ID
    WHERE r.OwnerComment IS NOT NULL;
END;
GO

EXEC sys.sp_settriggerorder @triggername = N'dbo.trg_ICAR_Alarm_Record_Stage', @order = N'Last', @stmttype = N'UPDATE';
EXEC sys.sp_settriggerorder @triggername = N'dbo.trg_ICAR_Alarm_Record_Stage', @order = N'Last', @stmttype = N'INSERT';
GO

ALTER PROCEDURE dbo.ICAR_Alarm_DailyRun @Site nvarchar(20) = NULL, @Queued int = NULL OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    DECLARE @today date = CAST(GETDATE() AS date), @link nvarchar(1000) = ISNULL(NULLIF(dbo.ICAR_Alarm_Cfg(N'OwnerPageUrl'), N''), ISNULL(dbo.ICAR_Alarm_Cfg(N'PortalUrl'), N'')),
            @opn nvarchar(1000) = ISNULL(NULLIF(dbo.ICAR_Alarm_Cfg(N'OpenTasksPageUrl'), N''), ISNULL(dbo.ICAR_Alarm_Cfg(N'PortalUrl'), N''));
    DECLARE @rem int = CAST(ISNULL(NULLIF(dbo.ICAR_Alarm_Cfg(N'ReminderDays'), N''), N'0') AS int), @esc int = CAST(ISNULL(dbo.ICAR_Alarm_Cfg(N'EscalationDays'), N'7') AS int);
    DECLARE @n TABLE (EventKey nvarchar(200), Code nvarchar(5), Site nvarchar(20), RecordID int, ToUser nvarchar(256), Recipients nvarchar(2000), Cc nvarchar(2000), Subject nvarchar(400), Body nvarchar(max), Link nvarchar(1000));

    /* obsolete due-date messages (status moved on or due date changed) are cancelled */
    UPDATE n SET CancelledOn = GETDATE()
    FROM dbo.ICAR_Alarm_Notification n JOIN dbo.ICAR_Alarm_Record_V r ON r.ID = n.RecordID
    WHERE n.SentOn IS NULL AND n.CancelledOn IS NULL AND n.Code IN (N'N2', N'N3')
      AND (r.OverdueEligible = 0 OR n.EventKey NOT LIKE n.Code + N'|' + CAST(r.ID AS nvarchar(10)) + N'|' + ISNULL(CONVERT(nvarchar(10), r.DueDate, 120), N'') + N'%');

    INSERT @n
    SELECT N'N2|' + CAST(r.ID AS nvarchar(10)) + N'|' + CONVERT(nvarchar(10), r.DueDate, 120), N'N2', r.Site, r.ID, r.Owner, dbo.ICAR_Alarm_UserEmail(r.Owner), NULL,
           N'[' + r.PlantName + N' ICAR ' + r.IcarNo + N'] '
             + CASE WHEN r.DueDate = @today THEN N'Due TODAY (' ELSE N'Due on ' END + CONVERT(nvarchar(11), r.DueDate, 106) + CASE WHEN r.DueDate = @today THEN N')' ELSE N'' END,
           N'Dear ' + ISNULL(dbo.ICAR_Alarm_UserName(r.Owner), N'owner') + N',' + NCHAR(10) + NCHAR(10)
             + N'ICAR ' + r.IcarNo + N' (' + r.Alarm + N') is due ' + CASE WHEN r.DueDate = @today THEN N'today, ' ELSE N'on ' END + CONVERT(nvarchar(11), r.DueDate, 106) + N'.' + NCHAR(10)
             + N'Current status: ' + r.Status + N'.' + NCHAR(10) + NCHAR(10)
             + N'Please record what you have done and move it to the next stage on the ICAR "My tasks" page, or agree a new due date with the AMS Champion.' + NCHAR(10) + NCHAR(10)
             + N'Link: ' + @link, @link
    FROM dbo.ICAR_Alarm_Record_V r
    WHERE r.OverdueEligible = 1 AND r.Owner IS NOT NULL AND r.DueDate BETWEEN @today AND DATEADD(day, @rem, @today) AND (@Site IS NULL OR r.Site = @Site)
    UNION ALL
    SELECT N'N3|' + CAST(r.ID AS nvarchar(10)) + N'|' + CONVERT(nvarchar(10), r.DueDate, 120) + N'|w' + CAST((r.DaysOverdue - 1) / 7 AS nvarchar(5)), N'N3', r.Site, r.ID, r.Owner, dbo.ICAR_Alarm_UserEmail(r.Owner), dbo.ICAR_Alarm_RoleEmails(N'Champion', r.Site),
           N'[' + r.PlantName + N' ICAR ' + r.IcarNo + N'] OVERDUE since ' + CONVERT(nvarchar(11), r.DueDate, 106),
           N'ICAR ' + r.IcarNo + N' (' + r.Alarm + N') is overdue by ' + CAST(r.DaysOverdue AS nvarchar(10)) + N' day(s) (due ' + CONVERT(nvarchar(11), r.DueDate, 106) + N', status ' + r.Status + N'). Please update the status or agree a new due date with the AMS Champion. Link: ' + @link, @link
    FROM dbo.ICAR_Alarm_Record_V r
    WHERE r.Overdue = 1 AND (@Site IS NULL OR r.Site = @Site);

    /* N4: one escalation digest per site and week for actions overdue by more than EscalationDays */
    INSERT @n
    SELECT N'N4|' + s.Site + N'|' + CONVERT(nvarchar(10), DATEADD(day, -(DATEDIFF(day, '19000101', @today) % 7), @today), 120), N'N4', s.Site, NULL, NULL,
           dbo.ICAR_Alarm_RoleEmails(N'Manager', s.Site),
           ISNULL(dbo.ICAR_Alarm_RoleEmails(N'Champion', s.Site) + N'; ', N'') + ISNULL(STUFF((SELECT DISTINCT N'; ' + dbo.ICAR_Alarm_UserEmail(r.Owner) FROM dbo.ICAR_Alarm_Record_V r
                  WHERE r.Site = s.Site AND r.Overdue = 1 AND r.DaysOverdue > @esc AND r.Owner IS NOT NULL FOR XML PATH(''), TYPE).value('.', 'nvarchar(2000)'), 1, 2, N''), N''),
           N'[' + s.PlantName + N' ICAR] Escalation - ' + CAST(x.n AS nvarchar(10)) + N' overdue actions',
           N'The following ICAR actions are overdue by more than ' + CAST(@esc AS nvarchar(5)) + N' days:' + NCHAR(10) +
           STUFF((SELECT NCHAR(10) + N'  ' + r.IcarNo + N'  ' + r.Alarm + N'  owner ' + ISNULL(r.OwnerName, N'-') + N'  due ' + CONVERT(nvarchar(11), r.DueDate, 106) + N'  ' + r.Status
                  FROM dbo.ICAR_Alarm_Record_V r WHERE r.Site = s.Site AND r.Overdue = 1 AND r.DaysOverdue > @esc ORDER BY r.DueDate FOR XML PATH(''), TYPE).value('.', 'nvarchar(max)'), 1, 1, N'')
           + NCHAR(10) + N'Link: ' + @opn, @opn
    FROM dbo.ICAR_Alarm_Site s
    CROSS APPLY (SELECT COUNT(*) AS n FROM dbo.ICAR_Alarm_Record_V r WHERE r.Site = s.Site AND r.Overdue = 1 AND r.DaysOverdue > @esc) x
    WHERE x.n > 0 AND s.Enabled = 1 AND (@Site IS NULL OR s.Site = @Site);

    INSERT dbo.ICAR_Alarm_Notification (EventKey, Code, Site, RecordID, ToUser, Recipients, Cc, Subject, Body, Link)
    SELECT n.EventKey, n.Code, n.Site, n.RecordID, n.ToUser, n.Recipients, n.Cc, n.Subject, n.Body, n.Link FROM @n n
    WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Notification x WHERE x.EventKey = n.EventKey);
    SET @Queued = @@ROWCOUNT;
END;
GO

/* ---------- e-mails sent by the AI scheduling engine through Asset Intellect's own SMTP ---------- */
IF OBJECT_ID('dbo.ICAR_Alarm_MailQueue_V','V') IS NULL EXEC('CREATE VIEW dbo.ICAR_Alarm_MailQueue_V AS SELECT 1 AS x');
GO

ALTER VIEW dbo.ICAR_Alarm_MailQueue_V
AS
/* What the scheduled task "ICAR - E-mail owners (AI SMTP)" watches: owner e-mails on assignment (N1) and on the due date (N2)
   queued in the last 30 days, only while NotificationsEnabled = 1, never for SELFTEST records. One row = one e-mail; the engine sends each new ID once. */
SELECT n.ID, n.Code, n.Site, n.RecordID, n.Recipients, n.Cc, n.Subject, n.Body, ISNULL(n.Link, N'') AS Link, n.QueuedOn
FROM dbo.ICAR_Alarm_Notification n
JOIN dbo.ICAR_Alarm_Record r ON r.ID = n.RecordID
WHERE n.Code IN (N'N1', N'N2') AND n.CancelledOn IS NULL AND n.QueuedOn >= DATEADD(day, -30, GETDATE())
  AND NULLIF(n.Recipients, N'') IS NOT NULL AND dbo.ICAR_Alarm_Cfg(N'NotificationsEnabled') = N'1'
  AND r.PITag NOT LIKE N'SELFTEST-%'    /* the self-test's throw-away ICARs are never e-mailed */
UNION ALL
/* ID 0 = a permanent marker row: the engine's "new SQL records" trigger only starts watching once its query returns a row,
   and the IDs it sees first are never sent. With this row it starts at once, so the first real e-mail is not swallowed. */
SELECT 0, N'INIT', NULL, NULL, NULL, NULL, N'(scheduler start marker - never sent)', NULL, N'', NULL;
GO

IF OBJECT_ID('dbo.ICAR_Alarm_MailTo_V','V') IS NULL EXEC('CREATE VIEW dbo.ICAR_Alarm_MailTo_V AS SELECT 1 AS x');
GO

ALTER VIEW dbo.ICAR_Alarm_MailTo_V
AS
/* The addresses of one queued e-mail (To + Cc), one per row - the scheduled task's recipient lookup:
   SELECT m.emailaddress FROM dbo.ICAR_Alarm_MailTo_V m WHERE m.ID = {ID} */
SELECT DISTINCT n.ID, LTRIM(RTRIM(s.value)) AS emailaddress
FROM dbo.ICAR_Alarm_Notification n
CROSS APPLY STRING_SPLIT(REPLACE(ISNULL(n.Recipients, N'') + N';' + ISNULL(n.Cc, N''), N',', N';'), N';') s
WHERE n.Code IN (N'N1', N'N2') AND LTRIM(RTRIM(s.value)) LIKE N'%_@_%';
GO

IF OBJECT_ID('dbo.ICAR_Alarm_MailRecipients','P') IS NOT NULL DROP PROCEDURE dbo.ICAR_Alarm_MailRecipients;   -- replaced by ICAR_Alarm_MailTo_V
GO

SET NOCOUNT ON;
UPDATE dbo.ICAR_Alarm_Config SET Value = N'0', Description = N'Due-date e-mail (N2) to the owner this many days before the due date. 0 = on the due date only ("Due TODAY").' WHERE Name = N'ReminderDays';
UPDATE dbo.ICAR_Alarm_Config SET Value = N'1', Description = N'1 = owner e-mails are sent (scheduled task "ICAR - E-mail owners (AI SMTP)"). 0 = nothing is sent (the off switch).' WHERE Name = N'NotificationsEnabled';
UPDATE dbo.ICAR_Alarm_Config SET Value = N'AIScheduler', Description = N'AIScheduler = the AI scheduling engine task sends N1 / N2 through Asset Intellect''s SMTP setting (dbo.ICAR_Alarm_MailQueue_V).' WHERE Name = N'MailSender';
GO

/* ---------- manager verification (27 Nov) and action-entry reset (29 Nov), same as ENG ---------- */
SET NOCOUNT ON;
UPDATE dbo.ICAR_Alarm_Transition SET Roles = N'Manager,Champion' WHERE FromStatus = N'Implemented' AND ToStatus = N'Verified';
UPDATE dbo.ICAR_Alarm_Transition SET Roles = N'Manager,Champion,Owner' WHERE FromStatus = N'Verified' AND ToStatus = N'Closed';
GO

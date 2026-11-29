/* ICAR update (ENG first, same as the Maaden build): owner directory (domain users in the owner drop-downs) and e-mail on re-assignment while In progress / Awaiting MOC */
GO
SET XACT_ABORT ON;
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
 (N'DirectoryDomain',     N'DIMENSIONSOFT', N'NetBIOS domain put in front of the login (DOMAIN\login) for the directory users.'),
 (N'DirectorySearchRoot', N'',       N'Optional LDAP path to limit the users, e.g. OU=Users,DC=maaden,DC=com,DC=sa. Blank = the whole domain of the account that runs the sync.'),
 (N'DirectoryFilter',     N'(&(objectCategory=person)(objectClass=user)(mail=*)(givenName=*)(!(userAccountControl:1.2.840.113556.1.4.803:=2)))',
                                     N'LDAP filter for the owner list. Default = enabled people with an e-mail address. Add (memberOf=CN=...) to limit to one AD group.')
) c(Name, Value, Description)
WHERE NOT EXISTS (SELECT 1 FROM dbo.ICAR_Alarm_Config x WHERE x.Name = c.Name);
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
EXEC sys.sp_settriggerorder @triggername = N'dbo.trg_ICAR_Alarm_Record_Stage', @order = N'Last', @stmttype = N'UPDATE';
EXEC sys.sp_settriggerorder @triggername = N'dbo.trg_ICAR_Alarm_Record_Stage', @order = N'Last', @stmttype = N'INSERT';
GO

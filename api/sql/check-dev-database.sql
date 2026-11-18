-- Safe, read-only preflight for the Survey Field Packet DEV database.
-- Execute against the SAME SERVER as production. No changes are made.
USE [bgeazrpowerappsDBDev];
GO

SELECT DB_NAME() AS ConnectedDatabase,
       @@SERVERNAME AS ConnectedSqlServer;
GO

-- All required application tables must exist in DEV.
SELECT required.SchemaName, required.ObjectName,
       CASE WHEN t.object_id IS NULL THEN 'MISSING' ELSE 'OK' END AS [Status]
FROM (VALUES
    ('dbo','Survey_FieldPacketChecklists'),
    ('dbo','Survey_FieldPacketPhases'),
    ('dbo','Survey_FieldPacketTaskCatalog')
) required(SchemaName,ObjectName)
LEFT JOIN sys.tables t
  ON t.name = required.ObjectName
 AND SCHEMA_NAME(t.schema_id) = required.SchemaName;
GO

-- These are *read dependencies* used by employee, project, and region pickers.
-- They must also be accessible from DEV, or the API needs a separately
-- configured, read-only source for reference data.
SELECT required.SchemaName, required.ObjectName,
       CASE WHEN o.object_id IS NULL THEN 'MISSING' ELSE 'OK' END AS [Status]
FROM (VALUES
    ('ukg','Employee'),
    ('ldw','DimProjectHeader'),
    ('vp','OrgMapping')
) required(SchemaName,ObjectName)
LEFT JOIN sys.objects o
  ON o.name = required.ObjectName
 AND SCHEMA_NAME(o.schema_id) = required.SchemaName
 AND o.type IN ('U','V','SN');
GO

-- The app expects a Region field on the parent, and three dispatch fields.
SELECT name, TYPE_NAME(user_type_id) AS DataType, max_length,
       is_nullable
FROM sys.columns
WHERE object_id = OBJECT_ID(N'dbo.Survey_FieldPacketChecklists')
  AND name IN ('Region','ApprovalDispatchStatus',
               'ApprovalDispatchId','ApprovalDispatchStartedAtUtc')
ORDER BY name;
GO

-- Seed script can populate DEV task catalog once its schema is present.
IF OBJECT_ID(N'dbo.Survey_FieldPacketTaskCatalog', N'U') IS NOT NULL
    EXEC sp_executesql N'
        SELECT COUNT(*) AS ActiveTaskOptions
        FROM dbo.Survey_FieldPacketTaskCatalog WHERE IsActive = 1';
GO

-- Check DEV login permissions from the same credentials used by the API.
SELECT USER_NAME() AS CurrentDatabaseUser,
       HAS_PERMS_BY_NAME(N'dbo.Survey_FieldPacketChecklists', 'OBJECT', 'SELECT') AS CanReadChecklists,
       HAS_PERMS_BY_NAME(N'dbo.Survey_FieldPacketChecklists', 'OBJECT', 'INSERT') AS CanCreateChecklists,
       HAS_PERMS_BY_NAME(N'dbo.Survey_FieldPacketChecklists', 'OBJECT', 'UPDATE') AS CanUpdateChecklists;
GO

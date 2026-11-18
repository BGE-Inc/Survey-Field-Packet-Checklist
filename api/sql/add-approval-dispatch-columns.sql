-- One-time DEV migration for safe, idempotent approval dispatch.
-- Run in bgeazrpowerappsDBDev before enabling the HTTP-triggered approval flow.
-- Adds columns to the existing parent table; creates no tables or indexes.
USE [bgeazrpowerappsDBDev];
GO

IF COL_LENGTH('dbo.Survey_FieldPacketChecklists', 'ApprovalDispatchStatus') IS NULL
BEGIN
    ALTER TABLE dbo.Survey_FieldPacketChecklists
        ADD ApprovalDispatchStatus NVARCHAR(20) NOT NULL
            CONSTRAINT DF_Survey_FieldPacketChecklists_ApprovalDispatchStatus
            DEFAULT (N'NotStarted');
END;
GO

IF COL_LENGTH('dbo.Survey_FieldPacketChecklists', 'ApprovalDispatchId') IS NULL
BEGIN
    ALTER TABLE dbo.Survey_FieldPacketChecklists
        ADD ApprovalDispatchId UNIQUEIDENTIFIER NULL;
END;
GO

IF COL_LENGTH('dbo.Survey_FieldPacketChecklists', 'ApprovalDispatchStartedAtUtc') IS NULL
BEGIN
    ALTER TABLE dbo.Survey_FieldPacketChecklists
        ADD ApprovalDispatchStartedAtUtc DATETIME2(3) NULL;
END;
GO

SELECT
    ID, JobName, Status, ApprovalDispatchStatus,
    ApprovalDispatchId, ApprovalDispatchStartedAtUtc
FROM dbo.Survey_FieldPacketChecklists
ORDER BY ID DESC;
GO

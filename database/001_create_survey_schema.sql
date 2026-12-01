/*
 Survey Field Packet Checklist - initial schema (Azure SQL Database)
 Target: bgeazrpowerappsDB
 Safe to re-run: CREATE only when objects do not exist.
 No DROP, DELETE, TRUNCATE, or existing-table modifications.
 Review and run in SSMS against the intended database.
*/
IF DB_NAME() <> N'bgeazrpowerappsDB'
    THROW 51000, 'Wrong database selected. Connect to bgeazrpowerappsDB.', 1;
GO
IF SCHEMA_ID(N'survey') IS NULL EXEC(N'CREATE SCHEMA survey');
GO
IF OBJECT_ID(N'survey.Requests', N'U') IS NULL
BEGIN
 CREATE TABLE survey.Requests (
  RequestId bigint IDENTITY(1,1) NOT NULL CONSTRAINT PK_survey_Requests PRIMARY KEY,
  LegacySharePointId int NULL,
  JobNames nvarchar(500) NOT NULL,
  JobNumbers nvarchar(250) NOT NULL,
  SiteAccess nvarchar(max) NULL,
  Comments nvarchar(max) NULL,
  Techs nvarchar(max) NULL,
  Status nvarchar(40) NOT NULL CONSTRAINT DF_survey_Requests_Status DEFAULT N'Draft',
  RequestedByObjectId uniqueidentifier NULL,
  RequestedByEmail nvarchar(320) NULL,
  CreatedByObjectId uniqueidentifier NULL,
  CreatedAtUtc datetime2(3) NOT NULL CONSTRAINT DF_survey_Requests_Created DEFAULT SYSUTCDATETIME(),
  UpdatedAtUtc datetime2(3) NOT NULL CONSTRAINT DF_survey_Requests_Updated DEFAULT SYSUTCDATETIME(),
  RowVersion rowversion NOT NULL,
  CONSTRAINT CK_survey_Requests_Status CHECK (Status IN (N'Draft',N'Pending Approval',N'Pending Changes',N'Approved',N'Complete',N'Cancelled'))
 );
 CREATE UNIQUE INDEX UX_survey_Requests_LegacySharePointId ON survey.Requests(LegacySharePointId) WHERE LegacySharePointId IS NOT NULL;
 CREATE INDEX IX_survey_Requests_Status_Created ON survey.Requests(Status,CreatedAtUtc DESC);
END;
GO
IF OBJECT_ID(N'survey.Phases', N'U') IS NULL
BEGIN
 CREATE TABLE survey.Phases (
  PhaseId bigint IDENTITY(1,1) NOT NULL CONSTRAINT PK_survey_Phases PRIMARY KEY,
  RequestId bigint NOT NULL,
  LegacySharePointId int NULL,
  PhaseNumber int NOT NULL,
  PhaseName nvarchar(250) NOT NULL,
  DueDate date NULL,
  Status nvarchar(40) NOT NULL CONSTRAINT DF_survey_Phases_Status DEFAULT N'Draft',
  CreatedAtUtc datetime2(3) NOT NULL CONSTRAINT DF_survey_Phases_Created DEFAULT SYSUTCDATETIME(),
  UpdatedAtUtc datetime2(3) NOT NULL CONSTRAINT DF_survey_Phases_Updated DEFAULT SYSUTCDATETIME(),
  RowVersion rowversion NOT NULL,
  CONSTRAINT FK_survey_Phases_Requests FOREIGN KEY (RequestId) REFERENCES survey.Requests(RequestId),
  CONSTRAINT UQ_survey_Phases_Request_Number UNIQUE (RequestId,PhaseNumber),
  CONSTRAINT CK_survey_Phases_Number CHECK (PhaseNumber > 0),
  CONSTRAINT CK_survey_Phases_Status CHECK (Status IN (N'Draft',N'Pending Approval',N'Pending Changes',N'Approved',N'Complete',N'Cancelled'))
 );
 CREATE UNIQUE INDEX UX_survey_Phases_LegacySharePointId ON survey.Phases(LegacySharePointId) WHERE LegacySharePointId IS NOT NULL;
END;
GO
IF OBJECT_ID(N'survey.PhaseSurveyTasks', N'U') IS NULL
BEGIN
 CREATE TABLE survey.PhaseSurveyTasks (
  SurveyTaskId bigint IDENTITY(1,1) NOT NULL CONSTRAINT PK_survey_PhaseSurveyTasks PRIMARY KEY,
  PhaseId bigint NOT NULL,
  SortOrder int NOT NULL CONSTRAINT DF_survey_Tasks_Sort DEFAULT 0,
  SurveyType nvarchar(150) NOT NULL,
  SurveySubType nvarchar(200) NULL,
  Notes nvarchar(max) NULL,
  CONSTRAINT FK_survey_Tasks_Phases FOREIGN KEY (PhaseId) REFERENCES survey.Phases(PhaseId)
 );
 CREATE INDEX IX_survey_Tasks_PhaseId ON survey.PhaseSurveyTasks(PhaseId,SortOrder);
END;
GO
IF OBJECT_ID(N'survey.PhaseDocuments', N'U') IS NULL
BEGIN
 CREATE TABLE survey.PhaseDocuments (
  DocumentId bigint IDENTITY(1,1) NOT NULL CONSTRAINT PK_survey_PhaseDocuments PRIMARY KEY,
  PhaseId bigint NOT NULL,
  VersionNumber int NOT NULL,
  BlobContainer nvarchar(120) NOT NULL,
  BlobName nvarchar(1024) NOT NULL,
  OriginalFileName nvarchar(260) NOT NULL,
  ContentType nvarchar(150) NOT NULL CONSTRAINT DF_survey_Docs_ContentType DEFAULT N'application/pdf',
  SizeBytes bigint NULL,
  Sha256 char(64) NULL,
  GeneratedAtUtc datetime2(3) NOT NULL CONSTRAINT DF_survey_Docs_Generated DEFAULT SYSUTCDATETIME(),
  GeneratedByObjectId uniqueidentifier NULL,
  CONSTRAINT FK_survey_Docs_Phases FOREIGN KEY (PhaseId) REFERENCES survey.Phases(PhaseId),
  CONSTRAINT UQ_survey_Docs_Phase_Version UNIQUE (PhaseId,VersionNumber),
  CONSTRAINT CK_survey_Docs_Version CHECK (VersionNumber > 0),
  CONSTRAINT CK_survey_Docs_Size CHECK (SizeBytes IS NULL OR SizeBytes >= 0)
 );
END;
GO
IF OBJECT_ID(N'survey.PhaseAttachments', N'U') IS NULL
BEGIN
 CREATE TABLE survey.PhaseAttachments (
  AttachmentId bigint IDENTITY(1,1) NOT NULL CONSTRAINT PK_survey_PhaseAttachments PRIMARY KEY,
  PhaseId bigint NOT NULL,
  BlobContainer nvarchar(120) NOT NULL,
  BlobName nvarchar(1024) NOT NULL,
  OriginalFileName nvarchar(260) NOT NULL,
  ContentType nvarchar(150) NULL,
  SizeBytes bigint NULL,
  UploadedByObjectId uniqueidentifier NULL,
  UploadedAtUtc datetime2(3) NOT NULL CONSTRAINT DF_survey_Attach_Uploaded DEFAULT SYSUTCDATETIME(),
  CONSTRAINT FK_survey_Attach_Phases FOREIGN KEY (PhaseId) REFERENCES survey.Phases(PhaseId)
 );
 CREATE INDEX IX_survey_Attach_PhaseId ON survey.PhaseAttachments(PhaseId);
END;
GO
IF OBJECT_ID(N'survey.ApprovalRequests', N'U') IS NULL
BEGIN
 CREATE TABLE survey.ApprovalRequests (
  ApprovalRequestId bigint IDENTITY(1,1) NOT NULL CONSTRAINT PK_survey_ApprovalRequests PRIMARY KEY,
  RequestId bigint NOT NULL,
  PhaseId bigint NULL,
  DocumentId bigint NULL,
  AttemptNumber int NOT NULL,
  Provider nvarchar(50) NOT NULL CONSTRAINT DF_survey_Approval_Provider DEFAULT N'MicrosoftApprovals',
  ExternalApprovalId nvarchar(250) NULL,
  ReviewerEmail nvarchar(320) NOT NULL,
  Status nvarchar(40) NOT NULL CONSTRAINT DF_survey_Approval_Status DEFAULT N'Pending',
  SubmittedAtUtc datetime2(3) NOT NULL CONSTRAINT DF_survey_Approval_Submitted DEFAULT SYSUTCDATETIME(),
  ResolvedAtUtc datetime2(3) NULL,
  CONSTRAINT FK_survey_Approval_Request FOREIGN KEY (RequestId) REFERENCES survey.Requests(RequestId),
  CONSTRAINT FK_survey_Approval_Phase FOREIGN KEY (PhaseId) REFERENCES survey.Phases(PhaseId),
  CONSTRAINT FK_survey_Approval_Document FOREIGN KEY (DocumentId) REFERENCES survey.PhaseDocuments(DocumentId),
  CONSTRAINT CK_survey_Approval_Attempt CHECK (AttemptNumber > 0),
  CONSTRAINT CK_survey_Approval_Status CHECK (Status IN (N'Pending',N'Approved',N'Changes Requested',N'Cancelled',N'Failed'))
 );
 CREATE INDEX IX_survey_Approval_Request ON survey.ApprovalRequests(RequestId,SubmittedAtUtc DESC);
 CREATE UNIQUE INDEX UX_survey_Approval_External ON survey.ApprovalRequests(Provider,ExternalApprovalId) WHERE ExternalApprovalId IS NOT NULL;
END;
GO
IF OBJECT_ID(N'survey.ApprovalDecisions', N'U') IS NULL
BEGIN
 CREATE TABLE survey.ApprovalDecisions (
  ApprovalDecisionId bigint IDENTITY(1,1) NOT NULL CONSTRAINT PK_survey_ApprovalDecisions PRIMARY KEY,
  ApprovalRequestId bigint NOT NULL,
  ReviewerObjectId uniqueidentifier NULL,
  ReviewerEmail nvarchar(320) NOT NULL,
  Decision nvarchar(40) NOT NULL,
  Comments nvarchar(max) NULL,
  DecidedAtUtc datetime2(3) NOT NULL CONSTRAINT DF_survey_Decisions_At DEFAULT SYSUTCDATETIME(),
  CONSTRAINT FK_survey_Decisions_Approval FOREIGN KEY (ApprovalRequestId) REFERENCES survey.ApprovalRequests(ApprovalRequestId),
  CONSTRAINT CK_survey_Decisions_Decision CHECK (Decision IN (N'Approved',N'Changes Requested'))
 );
 CREATE INDEX IX_survey_Decisions_Approval ON survey.ApprovalDecisions(ApprovalRequestId);
END;
GO
IF OBJECT_ID(N'survey.DocumentDeliveries', N'U') IS NULL
BEGIN
 CREATE TABLE survey.DocumentDeliveries (
  DeliveryId bigint IDENTITY(1,1) NOT NULL CONSTRAINT PK_survey_DocumentDeliveries PRIMARY KEY,
  DocumentId bigint NOT NULL,
  DestinationType nvarchar(40) NOT NULL,
  Destination nvarchar(2048) NOT NULL,
  Status nvarchar(40) NOT NULL CONSTRAINT DF_survey_Delivery_Status DEFAULT N'Pending',
  AttemptCount int NOT NULL CONSTRAINT DF_survey_Delivery_Attempts DEFAULT 0,
  LastAttemptAtUtc datetime2(3) NULL,
  DeliveredAtUtc datetime2(3) NULL,
  LastError nvarchar(2000) NULL,
  CONSTRAINT FK_survey_Delivery_Document FOREIGN KEY (DocumentId) REFERENCES survey.PhaseDocuments(DocumentId),
  CONSTRAINT CK_survey_Delivery_Type CHECK (DestinationType IN (N'LucidLink',N'Email',N'Other')),
  CONSTRAINT CK_survey_Delivery_Status CHECK (Status IN (N'Pending',N'In Progress',N'Complete',N'Failed')),
  CONSTRAINT CK_survey_Delivery_Attempts CHECK (AttemptCount >= 0)
 );
 CREATE INDEX IX_survey_Delivery_Status ON survey.DocumentDeliveries(Status,LastAttemptAtUtc);
END;
GO
IF OBJECT_ID(N'survey.RequestAuditLog', N'U') IS NULL
BEGIN
 CREATE TABLE survey.RequestAuditLog (
  AuditId bigint IDENTITY(1,1) NOT NULL CONSTRAINT PK_survey_RequestAuditLog PRIMARY KEY,
  RequestId bigint NOT NULL,
  PhaseId bigint NULL,
  ActorObjectId uniqueidentifier NULL,
  ActorEmail nvarchar(320) NULL,
  EventType nvarchar(100) NOT NULL,
  DetailsJson nvarchar(max) NULL,
  OccurredAtUtc datetime2(3) NOT NULL CONSTRAINT DF_survey_Audit_At DEFAULT SYSUTCDATETIME(),
  CONSTRAINT FK_survey_Audit_Request FOREIGN KEY (RequestId) REFERENCES survey.Requests(RequestId),
  CONSTRAINT FK_survey_Audit_Phase FOREIGN KEY (PhaseId) REFERENCES survey.Phases(PhaseId),
  CONSTRAINT CK_survey_Audit_Json CHECK (DetailsJson IS NULL OR ISJSON(DetailsJson) = 1)
 );
 CREATE INDEX IX_survey_Audit_Request ON survey.RequestAuditLog(RequestId,OccurredAtUtc DESC);
END;
GO
SELECT s.name AS SchemaName, t.name AS TableName
FROM sys.tables t JOIN sys.schemas s ON t.schema_id=s.schema_id
WHERE s.name=N'survey'
ORDER BY t.name;
GO

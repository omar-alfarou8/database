-- Newsroom Media Verification System
-- MS SQL Server (T-SQL) Creation and Sample Data Script

CREATE DATABASE NewsroomVerificationDB;
GO

USE NewsroomVerificationDB;
GO

CREATE TABLE Source (
    SourceID     INT IDENTITY(1,1) PRIMARY KEY,
    SourceName   NVARCHAR(100) NOT NULL,
    SourceType   NVARCHAR(20) NOT NULL,
    ContactPhone NVARCHAR(25) NULL,
    IsAnonymous  BIT NOT NULL DEFAULT 0,
    CONSTRAINT CK_Source_Type CHECK (SourceType IN ('Reporter', 'Agency', 'Public')),
    CONSTRAINT CK_Source_AnonPhone CHECK (
        (IsAnonymous = 1 AND ContactPhone IS NULL)
        OR (IsAnonymous = 0 AND ContactPhone IS NOT NULL)
    )
);

CREATE TABLE Editor (
    EditorID INT IDENTITY(1,1) PRIMARY KEY,
    FullName NVARCHAR(100) NOT NULL,
    Email    NVARCHAR(120) NOT NULL UNIQUE,
    Role     NVARCHAR(30) NOT NULL,
    CONSTRAINT CK_Editor_Role CHECK (Role IN ('Verification Editor', 'Senior Editor'))
);

CREATE TABLE MediaItem (
    ItemID             INT IDENTITY(1,1) PRIMARY KEY,
    Title              NVARCHAR(150) NOT NULL,
    MediaType          NVARCHAR(15) NOT NULL,
    Priority           NVARCHAR(15) NOT NULL DEFAULT 'Normal',
    ReceivedAt         DATETIME NOT NULL DEFAULT GETDATE(),
    CaptureLocation    NVARCHAR(100) NULL,
    CredentialStatus   NVARCHAR(15) NOT NULL DEFAULT 'None',
    VerificationStatus NVARCHAR(25) NOT NULL DEFAULT 'Pending',
    DecisionTime       DATETIME NULL,
    SourceID           INT NOT NULL,
    DecidedByEditorID  INT NULL,
    CONSTRAINT FK_MediaItem_Source FOREIGN KEY (SourceID) REFERENCES Source(SourceID),
    CONSTRAINT FK_MediaItem_Editor FOREIGN KEY (DecidedByEditorID) REFERENCES Editor(EditorID),
    CONSTRAINT CK_Media_Type CHECK (MediaType IN ('Video', 'Photo', 'Audio')),
    CONSTRAINT CK_Media_Priority CHECK (Priority IN ('Normal', 'Breaking')),
    CONSTRAINT CK_Media_Credential CHECK (CredentialStatus IN ('Valid', 'Edited', 'Invalid', 'None')),
    CONSTRAINT CK_Media_Status CHECK (
        VerificationStatus IN ('Pending', 'Verified', 'Verified with Caveats', 'Unverifiable', 'Fake')
    ),
    CONSTRAINT CK_Media_DecisionConsistency CHECK (
        (VerificationStatus = 'Pending' AND DecidedByEditorID IS NULL AND DecisionTime IS NULL)
        OR (VerificationStatus <> 'Pending' AND DecidedByEditorID IS NOT NULL AND DecisionTime IS NOT NULL)
    )
);

-- Weak entity owned by MediaItem (ServiceName is the partial key)
CREATE TABLE AICheck (
    ItemID      INT NOT NULL,
    ServiceName NVARCHAR(50) NOT NULL,
    FakeScore   DECIMAL(5,2) NOT NULL,
    CheckedAt   DATETIME NOT NULL DEFAULT GETDATE(),
    PRIMARY KEY (ItemID, ServiceName),
    CONSTRAINT FK_AICheck_MediaItem FOREIGN KEY (ItemID)
        REFERENCES MediaItem(ItemID) ON DELETE CASCADE,
    CONSTRAINT CK_AICheck_Score CHECK (FakeScore >= 0.00 AND FakeScore <= 100.00)
);

-- 1:1 with MediaItem (FK placed here because Investigation has total participation)
CREATE TABLE Investigation (
    InvestigationID  INT IDENTITY(1,1) PRIMARY KEY,
    ItemID           INT NOT NULL UNIQUE,
    AssignedEditorID INT NOT NULL,
    OpenedAt         DATETIME NOT NULL,
    ClosedAt         DATETIME NULL,
    StepsSummary     NVARCHAR(400) NOT NULL,
    CONSTRAINT FK_Investigation_MediaItem FOREIGN KEY (ItemID) REFERENCES MediaItem(ItemID),
    CONSTRAINT FK_Investigation_Editor FOREIGN KEY (AssignedEditorID) REFERENCES Editor(EditorID)
);

CREATE TABLE Evidence (
    EvidenceID      INT IDENTITY(1,1) PRIMARY KEY,
    InvestigationID INT NOT NULL,
    EvidenceType    NVARCHAR(40) NOT NULL,
    Description     NVARCHAR(300) NOT NULL,
    AttachedAt      DATETIME NOT NULL DEFAULT GETDATE(),
    CONSTRAINT FK_Evidence_Investigation FOREIGN KEY (InvestigationID)
        REFERENCES Investigation(InvestigationID) ON DELETE CASCADE,
    CONSTRAINT CK_Evidence_Type CHECK (
        EvidenceType IN ('Map Check', 'Reverse Search', 'Source Call', 'Metadata Check')
    )
);

CREATE TABLE Platform (
    PlatformID   INT IDENTITY(1,1) PRIMARY KEY,
    PlatformName NVARCHAR(60) NOT NULL UNIQUE,
    PlatformURL  NVARCHAR(200) NOT NULL
);

-- Bridge table from M:N relationship Published_On
CREATE TABLE Publication (
    ItemID      INT NOT NULL,
    PlatformID  INT NOT NULL,
    PublishedAt DATETIME NOT NULL DEFAULT GETDATE(),
    CaveatNote  NVARCHAR(250) NULL,
    IsWithdrawn BIT NOT NULL DEFAULT 0,
    PRIMARY KEY (ItemID, PlatformID),
    CONSTRAINT FK_Publication_MediaItem FOREIGN KEY (ItemID) REFERENCES MediaItem(ItemID),
    CONSTRAINT FK_Publication_Platform FOREIGN KEY (PlatformID) REFERENCES Platform(PlatformID)
);
GO

-- Insert Sources (8 rows: 3 Reporters, 2 Agencies, 3 Public including 2 anonymous)
INSERT INTO Source (SourceName, SourceType, ContactPhone, IsAnonymous) VALUES
('Yasmin Adel',      'Reporter', '01001234501', 0),
('Tarek Mansour',    'Reporter', '01001234502', 0),
('Salma Fawzy',      'Reporter', '01001234503', 0),
('Reuters Cairo',    'Agency',   '0225789001',  0),
('MENA News Agency', 'Agency',   '0223933000',  0),
('Mostafa Kamel',    'Public',   '01119876543', 0),
('Anon Tip #104',    'Public',   NULL,          1),
('Anon Tip #209',    'Public',   NULL,          1);

-- Insert Editors (5 rows: 2 Senior Editors, 3 Verification Editors)
-- Note: Editor 5 (Nadia Hassan) decides items directly without leading any Investigation
INSERT INTO Editor (FullName, Email, Role) VALUES
('Rania Khalil', 'rania.khalil@almasdar.eg', 'Senior Editor'),
('Heba Lotfy',   'heba.lotfy@almasdar.eg',   'Senior Editor'),
('Karim Tarek',  'karim.tarek@almasdar.eg',  'Verification Editor'),
('Sara Nabil',   'sara.nabil@almasdar.eg',   'Verification Editor'),
('Nadia Hassan', 'nadia.hassan@almasdar.eg', 'Verification Editor');

-- Insert Platforms (5 rows)
INSERT INTO Platform (PlatformName, PlatformURL) VALUES
('Website',    'https://www.almasdar.eg'),
('Mobile App', 'https://app.almasdar.eg'),
('YouTube',    'https://youtube.com/@almasdarnews'),
('Facebook',   'https://facebook.com/almasdarnews'),
('X',          'https://x.com/almasdarnews');

-- Insert MediaItems (14 rows)
-- Decided items with any AI score > 70 are decided by Senior Editors (EditorID 1 or 2)
INSERT INTO MediaItem
    (Title, MediaType, Priority, ReceivedAt, CaptureLocation, CredentialStatus, VerificationStatus, DecisionTime, SourceID, DecidedByEditorID)
VALUES
('Cairo Metro Line 3 Opening',          'Video', 'Breaking', '2026-12-01 09:00:00', 'Cairo',       'Valid',   'Verified',              '2026-12-01 09:08:00', 1, 3),
('Alexandria Corniche Wave Surge',      'Photo', 'Breaking', '2026-12-02 11:15:00', 'Alexandria',  'Valid',   'Verified',              '2026-12-02 11:22:00', 2, 5),
('Suez Canal Convoy Passage',           'Video', 'Normal',   '2026-12-03 08:30:00', 'Ismailia',    'Valid',   'Verified',              '2026-12-03 09:10:00', 4, 5),
('Press Briefing on Wheat Imports',     'Video', 'Normal',   '2026-12-04 10:00:00', 'New Capital', 'Valid',   'Verified',              '2026-12-04 10:35:00', 5, 4),
('Port Said Warehouse Fire Clip',       'Video', 'Breaking', '2026-12-05 14:10:00', 'Port Said',   'Edited',  'Verified with Caveats', '2026-12-05 14:24:00', 6, 3),
('Politician Statement Leak',           'Video', 'Breaking', '2026-12-06 19:40:00', 'Unknown',     'None',    'Fake',                  '2026-12-06 20:52:00', 7, 1),
('Fake Central Bank Rate Audio',        'Audio', 'Breaking', '2026-12-07 12:00:00', 'Unknown',     'Invalid', 'Fake',                  '2026-12-07 12:18:00', 7, 2),
('Old Flood Photo Reshared as Giza',    'Photo', 'Normal',   '2026-12-08 07:20:00', 'Giza',        'None',    'Fake',                  '2026-12-08 10:05:00', 8, 2),
('Altered Airport Crowd Footage',       'Video', 'Normal',   '2026-12-09 15:00:00', 'Cairo',       'Edited',  'Fake',                  '2026-12-09 17:30:00', 8, 1),
('Night Protest Street Audio',          'Audio', 'Normal',   '2026-12-10 21:00:00', 'Unknown',     'None',    'Unverifiable',          '2026-12-11 09:00:00', 6, 4),
('Stadium Expansion Aerial Shot',       'Photo', 'Normal',   '2026-12-11 13:10:00', 'Borg El Arab','Valid',   'Verified with Caveats', '2026-12-11 14:40:00', 3, 2),
('Ring Road Accident Video',            'Video', 'Breaking', '2026-12-12 16:05:00', 'Giza',        'None',    'Pending',               NULL,                  6, NULL),
('Unconfirmed Ministerial Memo Photo',  'Photo', 'Breaking', '2026-12-13 08:50:00', 'Cairo',       'None',    'Pending',               NULL,                  7, NULL),
('Aswan Solar Park Maintenance Clip',   'Video', 'Normal',   '2026-12-14 09:30:00', 'Aswan',       'Valid',   'Pending',               NULL,                  3, NULL);

-- Insert AICheck (28 rows: 2 services per item)
-- Disagreements >= 35 on Items 5 (18.5 vs 58.0 = 39.5), 11 (21.0 vs 74.0 = 53.0), 12 (22.0 vs 78.5 = 56.5)
INSERT INTO AICheck (ItemID, ServiceName, FakeScore, CheckedAt) VALUES
(1,  'SensityAI', 6.50,  '2026-12-01 09:01:00'),
(1,  'TrueMedia', 9.20,  '2026-12-01 09:01:30'),
(2,  'SensityAI', 4.10,  '2026-12-02 11:16:00'),
(2,  'TrueMedia', 7.80,  '2026-12-02 11:16:20'),
(3,  'SensityAI', 11.00, '2026-12-03 08:32:00'),
(3,  'TrueMedia', 14.50, '2026-12-03 08:32:40'),
(4,  'SensityAI', 12.30, '2026-12-04 10:02:00'),
(4,  'TrueMedia', 10.90, '2026-12-04 10:02:30'),
(5,  'SensityAI', 18.50, '2026-12-05 14:11:00'),
(5,  'TrueMedia', 58.00, '2026-12-05 14:12:00'),
(6,  'SensityAI', 91.40, '2026-12-06 19:42:00'),
(6,  'TrueMedia', 86.20, '2026-12-06 19:43:00'),
(7,  'SensityAI', 88.00, '2026-12-07 12:01:00'),
(7,  'TrueMedia', 79.50, '2026-12-07 12:02:00'),
(8,  'SensityAI', 62.00, '2026-12-08 07:22:00'),
(8,  'TrueMedia', 71.50, '2026-12-08 07:22:45'),
(9,  'SensityAI', 77.20, '2026-12-09 15:02:00'),
(9,  'TrueMedia', 83.60, '2026-12-09 15:03:00'),
(10, 'SensityAI', 48.00, '2026-12-10 21:02:00'),
(10, 'TrueMedia', 54.50, '2026-12-10 21:02:30'),
(11, 'SensityAI', 21.00, '2026-12-11 13:12:00'),
(11, 'TrueMedia', 74.00, '2026-12-11 13:12:40'),
(12, 'SensityAI', 22.00, '2026-12-12 16:06:00'),
(12, 'TrueMedia', 78.50, '2026-12-12 16:07:00'),
(13, 'SensityAI', 68.40, '2026-12-13 08:51:00'),
(13, 'TrueMedia', 73.10, '2026-12-13 08:51:30'),
(14, 'SensityAI', 8.00,  '2026-12-14 09:31:00'),
(14, 'TrueMedia', 11.40, '2026-12-14 09:31:20');

-- Insert Investigations (7 rows)
-- Editors 1, 2, 3, 4 lead investigations; Editor 5 has none
INSERT INTO Investigation (ItemID, AssignedEditorID, OpenedAt, ClosedAt, StepsSummary) VALUES
(5,  3, '2026-12-05 14:13:00', '2026-12-05 14:23:00', 'Called eyewitness, matched smoke plume with local weather radar'),
(6,  1, '2026-12-06 19:45:00', '2026-12-06 20:50:00', 'Frame-by-frame lip-sync check, contacted official spokesperson'),
(7,  2, '2026-12-07 12:03:00', '2026-12-07 12:17:00', 'Compared voice spectrum with official archive, checked CBE site'),
(8,  2, '2026-12-08 07:30:00', '2026-12-08 10:00:00', 'Reverse image search and weather history check for Giza'),
(9,  1, '2026-12-09 15:10:00', '2026-12-09 17:25:00', 'Checked flight schedules, inspected background signage via zoom'),
(10, 4, '2026-12-10 21:10:00', '2026-12-11 08:55:00', 'Attempted source callback, checked ambient audio landmarks'),
(12, 3, '2026-12-12 16:08:00', NULL,                  'Comparing overpass signs on Google Earth, waiting for traffic report');

-- Insert Evidence (11 rows across the 7 investigations)
INSERT INTO Evidence (InvestigationID, EvidenceType, Description, AttachedAt) VALUES
(1, 'Source Call',    'Eyewitness confirmed filming clip and adjusting brightness only', '2026-12-05 14:16:00'),
(1, 'Map Check',      'Smoke direction matched Port Said coastal wind radar at 14:00',   '2026-12-05 14:20:00'),
(2, 'Metadata Check', 'Audio-lip mismatch and synthetic voice artifacts at 00:14',       '2026-12-06 20:10:00'),
(2, 'Source Call',    'Official spokesperson confirmed no such speech took place',       '2026-12-06 20:35:00'),
(3, 'Metadata Check', 'Voice spectrum showed cloning patterns against archive speech',   '2026-12-07 12:08:00'),
(3, 'Reverse Search', 'No rate change notice published on Central Bank official site',   '2026-12-07 12:14:00'),
(4, 'Reverse Search', 'Identical photo found in a 2022 blog post from another city',     '2026-12-08 08:15:00'),
(4, 'Map Check',      'Street sign in background does not match Giza municipality',      '2026-12-08 09:20:00'),
(5, 'Metadata Check', 'Duplicated crowd segments visible in right half of video frame',  '2026-12-09 16:10:00'),
(6, 'Source Call',    'Caller could not confirm exact street name; no other witnesses',  '2026-12-11 08:20:00'),
(7, 'Map Check',      'Overpass sign matches Ring Road near El-Maadi exit',              '2026-12-12 16:25:00');

-- Insert Publications (15 rows total: 13 live + 2 withdrawn for Item 8 which was later marked Fake)
INSERT INTO Publication (ItemID, PlatformID, PublishedAt, CaveatNote, IsWithdrawn) VALUES
(1,  1, '2026-12-01 09:10:00', NULL, 0),
(1,  2, '2026-12-01 09:10:00', NULL, 0),
(1,  3, '2026-12-01 09:12:00', NULL, 0),
(1,  4, '2026-12-01 09:12:00', NULL, 0),
(2,  1, '2026-12-02 11:25:00', NULL, 0),
(2,  4, '2026-12-02 11:26:00', NULL, 0),
(2,  5, '2026-12-02 11:26:00', NULL, 0),
(3,  1, '2026-12-03 09:15:00', NULL, 0),
(3,  3, '2026-12-03 09:18:00', NULL, 0),
(4,  1, '2026-12-04 10:40:00', NULL, 0),
(5,  1, '2026-12-05 14:26:00', 'Clip is trimmed and color-adjusted by the source.', 0),
(5,  5, '2026-12-05 14:27:00', 'Clip is trimmed and color-adjusted by the source.', 0),
(11, 1, '2026-12-11 14:45:00', 'Heavy compression triggered one false-positive AI alert; RAW file verified.', 0),
(8,  4, '2026-12-08 07:35:00', NULL, 1),
(8,  5, '2026-12-08 07:35:00', NULL, 1);
GO

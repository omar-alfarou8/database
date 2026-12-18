-- Newsroom Media Verification System
-- 10 Non-Trivial MS SQL Server (T-SQL) Queries
-- Minimum required: 8 queries (2 aggregate, 2 sub-queries, 2 joining >2 relations)

USE NewsroomVerificationDB;
GO

-- PART A: AGGREGATE QUERIES

-- Q1: Submission count, fake count, and fake percentage grouped by source type.
SELECT
    s.SourceType,
    COUNT(m.ItemID) AS TotalSubmissions,
    SUM(CASE WHEN m.VerificationStatus = 'Fake' THEN 1 ELSE 0 END) AS FakeCount,
    CAST(
        100.0 * SUM(CASE WHEN m.VerificationStatus = 'Fake' THEN 1 ELSE 0 END)
        / COUNT(m.ItemID)
        AS DECIMAL(5,2)
    ) AS FakePercentage
FROM Source s
INNER JOIN MediaItem m ON s.SourceID = m.SourceID
GROUP BY s.SourceType
ORDER BY FakePercentage DESC;

-- Q2: Average, fastest, and slowest verification time (in minutes) by priority.
SELECT
    m.Priority,
    COUNT(m.ItemID) AS DecidedItems,
    CAST(AVG(1.0 * DATEDIFF(MINUTE, m.ReceivedAt, m.DecisionTime)) AS DECIMAL(10,2)) AS AvgMinutes,
    MIN(DATEDIFF(MINUTE, m.ReceivedAt, m.DecisionTime)) AS FastestMinutes,
    MAX(DATEDIFF(MINUTE, m.ReceivedAt, m.DecisionTime)) AS SlowestMinutes
FROM MediaItem m
WHERE m.VerificationStatus <> 'Pending'
GROUP BY m.Priority
ORDER BY AvgMinutes ASC;

-- Q3: Unreliable sources with at least 2 items whose average AI fake score exceeds 55%.
SELECT
    s.SourceID,
    s.SourceName,
    s.SourceType,
    COUNT(DISTINCT m.ItemID) AS ItemsSubmitted,
    CAST(AVG(a.FakeScore) AS DECIMAL(5,2)) AS AvgFakeScore
FROM Source s
INNER JOIN MediaItem m ON s.SourceID = m.SourceID
INNER JOIN AICheck a ON m.ItemID = a.ItemID
GROUP BY s.SourceID, s.SourceName, s.SourceType
HAVING COUNT(DISTINCT m.ItemID) >= 2 AND AVG(a.FakeScore) > 55.00
ORDER BY AvgFakeScore DESC;

-- PART B: SUB-QUERY QUERIES

-- Q4: Pending media items whose highest AI score exceeds the overall average score.
SELECT
    m.ItemID,
    m.Title,
    m.Priority,
    MAX(a.FakeScore) AS HighestScore
FROM MediaItem m
INNER JOIN AICheck a ON m.ItemID = a.ItemID
WHERE m.VerificationStatus = 'Pending'
GROUP BY m.ItemID, m.Title, m.Priority
HAVING MAX(a.FakeScore) > (
    SELECT AVG(FakeScore)
    FROM AICheck
)
ORDER BY HighestScore DESC;

-- Q5: Media items where the two AI services strongly disagree (spread >= 35 points).
SELECT
    m.ItemID,
    m.Title,
    m.VerificationStatus,
    diff.MinScore,
    diff.MaxScore,
    diff.ScoreDifference
FROM MediaItem m
INNER JOIN (
    SELECT
        ItemID,
        MIN(FakeScore) AS MinScore,
        MAX(FakeScore) AS MaxScore,
        MAX(FakeScore) - MIN(FakeScore) AS ScoreDifference
    FROM AICheck
    GROUP BY ItemID
) AS diff ON m.ItemID = diff.ItemID
WHERE diff.ScoreDifference >= 35.00
ORDER BY diff.ScoreDifference DESC;

-- Q6: Editors who made final decisions on items but never led a manual investigation.
SELECT
    e.EditorID,
    e.FullName,
    e.Role
FROM Editor e
WHERE EXISTS (
    SELECT 1
    FROM MediaItem m
    WHERE m.DecidedByEditorID = e.EditorID
)
AND NOT EXISTS (
    SELECT 1
    FROM Investigation i
    WHERE i.AssignedEditorID = e.EditorID
);

-- PART C: MULTI-TABLE JOIN QUERIES (MORE THAN 2 RELATIONS)

-- Q7 (5 tables): Full investigation log with source, lead editor, and evidence count.
SELECT
    i.InvestigationID,
    m.Title,
    m.Priority,
    s.SourceName,
    e.FullName AS LeadEditor,
    m.VerificationStatus,
    COUNT(ev.EvidenceID) AS EvidenceCount
FROM Investigation i
INNER JOIN MediaItem m ON i.ItemID = m.ItemID
INNER JOIN Source s ON m.SourceID = s.SourceID
INNER JOIN Editor e ON i.AssignedEditorID = e.EditorID
LEFT JOIN Evidence ev ON i.InvestigationID = ev.InvestigationID
GROUP BY i.InvestigationID, m.Title, m.Priority, s.SourceName,
         e.FullName, m.VerificationStatus, i.OpenedAt
ORDER BY i.OpenedAt DESC;

-- Q8 (4 tables): Publication audit showing item, deciding editor, platform, and withdrawal status.
SELECT
    m.Title,
    m.VerificationStatus,
    e.FullName AS DecidedBy,
    pl.PlatformName,
    p.PublishedAt,
    CASE WHEN p.IsWithdrawn = 1 THEN 'Withdrawn' ELSE 'Live' END AS PublishState
FROM Publication p
INNER JOIN MediaItem m ON p.ItemID = m.ItemID
INNER JOIN Platform pl ON p.PlatformID = pl.PlatformID
INNER JOIN Editor e ON m.DecidedByEditorID = e.EditorID
ORDER BY p.PublishedAt DESC, pl.PlatformName ASC;

-- Q9 (3 tables): High-risk breaking news items with any AI score above 70%.
SELECT
    m.ItemID,
    m.Title,
    s.SourceName,
    s.SourceType,
    a.ServiceName,
    a.FakeScore,
    m.VerificationStatus
FROM MediaItem m
INNER JOIN Source s ON m.SourceID = s.SourceID
INNER JOIN AICheck a ON m.ItemID = a.ItemID
WHERE m.Priority = 'Breaking' AND a.FakeScore > 70.00
ORDER BY a.FakeScore DESC;

-- Q10 (5 tables): Live platform count per published item with source and deciding editor.
SELECT
    m.ItemID,
    m.Title,
    s.SourceName,
    e.FullName AS DecidedBy,
    COUNT(pl.PlatformID) AS LivePlatforms
FROM MediaItem m
INNER JOIN Source s ON m.SourceID = s.SourceID
INNER JOIN Editor e ON m.DecidedByEditorID = e.EditorID
INNER JOIN Publication p ON m.ItemID = p.ItemID
INNER JOIN Platform pl ON p.PlatformID = pl.PlatformID
WHERE p.IsWithdrawn = 0
GROUP BY m.ItemID, m.Title, s.SourceName, e.FullName
ORDER BY LivePlatforms DESC, m.Title ASC;
GO

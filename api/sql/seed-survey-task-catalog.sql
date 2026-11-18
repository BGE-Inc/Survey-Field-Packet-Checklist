-- Optional one-time, idempotent seed of the 41 original DEV survey task choices.
-- Execute in bgeazrpowerappsDBDev after creating dbo.Survey_FieldPacketTaskCatalog.
-- Existing matching (SurveyType, SurveySubType) rows are preserved.

USE [bgeazrpowerappsDBDev];
GO

WITH SourceData (SurveyType, SurveySubType, IsActive) AS (
    SELECT * FROM (VALUES
    (N'Boundary Survey', N'Locate all subject tract property corners and corners across any adjacent row and adjoining property.', 1),
    (N'Boundary Survey', N'Map all improvements on or within 15 feet of the subject tract boundary.', 1),
    (N'Boundary Survey', N'Map opposite side of any streets adjacent to the subject tract up to the back of curb with any utilities in ROW.', 1),
    (N'Boundary Survey', N'Measure any buildings on the subject tract.', 1),
    (N'Boundary Survey', N'Obtain building heights of any structures on the subject tract.', 1),
    (N'Boundary Survey', N'If an apartment complex, obtain a business card for the address.', 1),
    (N'Boundary Survey', N'Count Parking Spaces.', 1),
    (N'Boundary Survey', N'Locate property corners on the subject tract, along with any occupation on the boundary line.', 1),
    (N'Boundary Survey', N'Pick up all utilities on or near the subject tract.', 1),
    (N'Boundary Survey', N'Boundary sketch of the subject tract with point numbers and description of property corners with corners labeled at, below, or above grade.', 1),
    (N'Topo Survey', N'Establish at minimum 2 TBMs, and in notes with descriptions and what the elevations are based on.', 1),
    (N'Topo Survey', N'Inverts on storm manholes and structures.', 1),
    (N'Topo Survey', N'Inverts on sanitary manholes.', 1),
    (N'Topo Survey', N'Grid Size', 1),
    (N'Topo Survey', N'Tree Size''s/Special or Additional Instructions', 1),
    (N'Topo Survey', N'Topo any ROW adjacent to the subject tract up to the gutter of the street.', 1),
    (N'Topo Survey', N'Pick up marked utilities. (pin flags/paint)', 1),
    (N'Topo Survey', N'Topo the entire ROW of any roads adjacent to the subject tract.', 1),
    (N'Topo Survey', N'Pick up traffic lane paint stripes.', 1),
    (N'Sanitary Staking', N'All centerline, offsets, and line-only observations stored, with O/S distances in code.', 1),
    (N'Sanitary Staking', N'Cutsheet flowlines checked and verified to approved plans.', 1),
    (N'Sanitary Staking', N'Tie to existing elevation has been established and flow has been proven.', 1),
    (N'Sanitary Staking', N'Level loops started from a known control point and closed to a different point from the start.', 1),
    (N'Sanitary Staking', N'Level notes checked and compared to cutsheet for correct cuts/fills.', 1),
    (N'Storm Staking', N'All centerline, offsets, and line-only observations stored, with O/S distances in code.', 1),
    (N'Storm Staking', N'Cutsheet flowlines checked and verified to approved plans.', 1),
    (N'Storm Staking', N'Tie to existing elevation has been established and flow has been proven.', 1),
    (N'Storm Staking', N'Level loops started from a known control point and closed to a different point from the start.', 1),
    (N'Storm Staking', N'Level notes checked and compared to cutsheet for correct cuts/fills.', 1),
    (N'Water/NPWL/Force Main Staking', N'All centerline, offsets, and line-only observations stored, with O/S distances in code.', 1),
    (N'Water/NPWL/Force Main Staking', N'Point map reviewed to ensure location of points falls on waterline.', 1),
    (N'Fill Staking', N'Point map reviewed to ensure location of points falls on the lot corner/building line.', 1),
    (N'Fill Staking', N'Point elevation calcs periodically checked against the grading plan.', 1),
    (N'Paving Staking', N'Robot setup proved to another point as a foresight check.', 1),
    (N'Paving Staking', N'3 to 6 as-staked points per Robot setup checked with level to approved plan elevations.', 1),
    (N'Post Construction As-Built Survey', N'Topo of lots.', 1),
    (N'Post Construction As-Built Survey', N'Topo of reserves.', 1),
    (N'Post Construction As-Built Survey', N'Topo of paving.', 1),
    (N'Post Construction As-Built Survey', N'Topo of storm w/inverts.', 1),
    (N'Post Construction As-Built Survey', N'Topo of sanitary w/inverts.', 1),
    (N'Post Construction As-Built Survey', N'Location of water valves & hydrants.', 1)
    ) AS V(SurveyType, SurveySubType, IsActive)
)
INSERT dbo.Survey_FieldPacketTaskCatalog (SurveyType, SurveySubType, IsActive)
SELECT s.SurveyType, s.SurveySubType, s.IsActive
FROM SourceData s
WHERE NOT EXISTS (
    SELECT 1 FROM dbo.Survey_FieldPacketTaskCatalog t
    WHERE t.SurveyType = s.SurveyType AND t.SurveySubType = s.SurveySubType
);
GO

SELECT COUNT(*) AS TaskCatalogRows FROM dbo.Survey_FieldPacketTaskCatalog;

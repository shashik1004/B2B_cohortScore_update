/* =============================================================================
   B2B Funded Volume by Client Score Band (Favourable / Neutral / Unfavourable)
   -----------------------------------------------------------------------------
   Purpose : Returns the numbers behind the "B2B Funded Volume" stacked 100% bar
             chart - for each funding period, the share of B2B (Correspondent /
             Co-Issue) funded volume that came from Favourable, Neutral and
             Unfavourable clients.
   Server  : VMC2VMDBRADC01P  (all objects fully qualified - run from any database)
   Access  : Read-only. No temp tables, no writes.
   Output  : One row per funding period, already in chart order.
   Python  : repo/python/B2B_Client_Band_Mix_Funded_Volume.ipynb

   HOW THE NUMBERS ARE BUILT
   1. Client band  - taken from Analytics_Rpt.md.B2B_ClientScore_final, which holds
                     each client's score for the static scoring window
                     (2025-10-31 to 2026-05-31).
                       Z            = TotalScore on the MetricName = 'Total' row
                       Favourable   : TotalScore >= Z x 1.25   (FUN_Classification = 'F')
                       Unfavourable : TotalScore <  Z x 0.75   (FUN_Classification = 'U')
                       Neutral      : everything else          (FUN_Classification = 'N')
   2. Funded volume - adm.ODS.vwOrigLoan: Correspondent / Co-Issue, non-Reverse,
                     FundedLoanAmt > 0, excluding loans flagged XFER or Bulk in
                     B2BPricingHist (same filters as the B2B scoring report).
   3. Period       - funding months up to @LastQuarterlyDt are grouped into
                     quarters (Q1'2024 ...); later months are shown individually.
   4. Tagging      - every client keeps the band from step 1 in every period.
                     Clients not found in the score table are treated as Neutral
                     (see NotScored_* columns for how much volume this affects).
   5. Share        - band funded volume / total funded volume in the period.
   NOTE: bands are fixed, so the trend shows a change in WHICH clients fund volume,
         not a change in client scores.

   BUILDING THE CHART IN EXCEL
   1. Run the query, copy the results with headers into Excel.
   2. Select columns Period, Favourable_Pct, Neutral_Pct, Unfavourable_Pct.
   3. Insert > Column Chart > 100% Stacked Column.
   4. Colours: Favourable #0A8A0A (green), Neutral #F2E205 (yellow),
      Unfavourable #FF4545 (red).
   5. Data labels: Add Data Labels > Format Data Labels > "Value From Cells" and
      point each series at its *_Label column. These labels are whole percents
      rounded so every bar adds up to exactly 100%.
      (The Python chart hides labels below 2%.)
   ============================================================================= */

SET NOCOUNT ON;

-- ----------------------------- Inputs ---------------------------------------
DECLARE @FundBeginDt     date = '2024-01-01';  -- first funding date on the chart
DECLARE @FundEndDt       date = '2026-10-31';  -- last funding date on the chart
DECLARE @LastQuarterlyDt date = '2025-12-31';  -- months on/before this are shown as quarters

WITH
-- Step 1: band for every scored client (one row per client)
ClientBand AS (
    SELECT UPPER(LTRIM(RTRIM(s.MetricValue))) AS ClientKey,
           s.FUN_Classification              AS Band
    FROM Analytics_Rpt.md.B2B_ClientScore_final s
    WHERE s.MetricName = 'Client'
),

-- Step 2 + 3: eligible funded loans, each assigned to its reporting period
FundedLoans AS (
    SELECT UPPER(LTRIM(RTRIM(a.Client))) AS ClientKey,
           CASE WHEN a.FundDt < DATEADD(DAY, 1, @LastQuarterlyDt)
                THEN DATEFROMPARTS(YEAR(a.FundDt), (DATEPART(QUARTER, a.FundDt) - 1) * 3 + 1, 1)
                ELSE DATEFROMPARTS(YEAR(a.FundDt), MONTH(a.FundDt), 1)
           END                                 AS PeriodStart,
           CAST(a.FundedLoanAmt AS float)      AS FundedLoanAmt
    FROM adm.ODS.vwOrigLoan a
    WHERE a.Channel IN ('Correspondent', 'Co-Issue')
      AND a.Client IS NOT NULL
      AND a.FundDt BETWEEN @FundBeginDt AND @FundEndDt
      AND a.FundedLoanAmt > 0
      AND a.MortgageType <> 'Reverse'
      AND NOT EXISTS (
          SELECT 1
          FROM Analytics_Rpt.md.B2BPricingHist h
          WHERE h.LoanNum = a.LoanNum
            AND (h.ResolType = 'XFER' OR h.Channel = 'Bulk')
      )
),

-- Step 4: client x period volume, tagged with the client's band
ClientPeriod AS (
    SELECT f.PeriodStart,
           f.ClientKey,
           COALESCE(b.Band, 'N')                       AS Band,   -- not scored -> Neutral
           CASE WHEN b.ClientKey IS NULL THEN 1 ELSE 0 END AS NotScored,
           COUNT(*)                                    AS LoanCt,
           SUM(f.FundedLoanAmt)                        AS FundedLoanAmt
    FROM FundedLoans f
    LEFT JOIN ClientBand b ON b.ClientKey = f.ClientKey
    GROUP BY f.PeriodStart, f.ClientKey, b.Band, b.ClientKey
),

Bands AS (
    SELECT Band, BandOrder
    FROM (VALUES ('F', 1), ('N', 2), ('U', 3)) v (Band, BandOrder)
),

-- Every period x every band, so a band with no volume still shows as 0
BandVolume AS (
    SELECT p.PeriodStart,
           bd.Band,
           bd.BandOrder,
           COUNT(cp.ClientKey)                        AS Clients,
           COALESCE(SUM(cp.LoanCt), 0)                AS LoanCt,
           COALESCE(SUM(cp.FundedLoanAmt), 0)         AS FundedLoanAmt,
           COALESCE(SUM(cp.NotScored), 0)             AS NotScoredClients,
           COALESCE(SUM(cp.NotScored * cp.FundedLoanAmt), 0) AS NotScoredAmt
    FROM (SELECT DISTINCT PeriodStart FROM ClientPeriod) p
    CROSS JOIN Bands bd
    LEFT JOIN ClientPeriod cp
           ON cp.PeriodStart = p.PeriodStart
          AND cp.Band        = bd.Band
    GROUP BY p.PeriodStart, bd.Band, bd.BandOrder
),

-- Step 5: share of period volume
BandShare AS (
    SELECT bv.*,
           bv.FundedLoanAmt / SUM(bv.FundedLoanAmt) OVER (PARTITION BY bv.PeriodStart)         AS VolumeShare,
           100.0 * bv.FundedLoanAmt / SUM(bv.FundedLoanAmt) OVER (PARTITION BY bv.PeriodStart) AS RawPct
    FROM BandVolume bv
),

-- Whole-percent chart labels that add to exactly 100 per bar (largest-remainder):
-- round every band down, then give the missing points to the largest remainders.
LabelPrep AS (
    SELECT bs.*,
           FLOOR(bs.RawPct)                                                     AS FloorPct,
           100 - SUM(FLOOR(bs.RawPct)) OVER (PARTITION BY bs.PeriodStart)       AS PointsShort,
           ROW_NUMBER() OVER (PARTITION BY bs.PeriodStart
                              ORDER BY bs.RawPct - FLOOR(bs.RawPct) DESC, bs.BandOrder) AS RemainderRank
    FROM BandShare bs
),
Labelled AS (
    SELECT lp.*,
           CAST(lp.FloorPct + CASE WHEN lp.RemainderRank <= lp.PointsShort THEN 1 ELSE 0 END AS int) AS LabelPct
    FROM LabelPrep lp
)

-- ----------------------------- Result ---------------------------------------
SELECT
    ROW_NUMBER() OVER (ORDER BY l.PeriodStart)                                   AS PeriodOrder,
    CASE WHEN l.PeriodStart <= @LastQuarterlyDt
         THEN 'Q' + CAST(DATEPART(QUARTER, l.PeriodStart) AS varchar(1)) + '''' + CAST(YEAR(l.PeriodStart) AS varchar(4))
         ELSE FORMAT(l.PeriodStart, 'MMM-yy', 'en-US')
    END                                                                          AS Period,
    CASE WHEN l.PeriodStart <= @LastQuarterlyDt THEN 'Quarter' ELSE 'Month' END AS PeriodType,
    l.PeriodStart,

    -- Chart series: share of funded volume (format as %)
    CAST(SUM(CASE WHEN l.Band = 'F' THEN l.VolumeShare END) AS decimal(9, 6))     AS Favourable_Pct,
    CAST(SUM(CASE WHEN l.Band = 'N' THEN l.VolumeShare END) AS decimal(9, 6))     AS Neutral_Pct,
    CAST(SUM(CASE WHEN l.Band = 'U' THEN l.VolumeShare END) AS decimal(9, 6))     AS Unfavourable_Pct,

    -- Chart data labels (whole %, each bar sums to exactly 100%)
    MAX(CASE WHEN l.Band = 'F' THEN CAST(l.LabelPct AS varchar(3)) + '%' END)    AS Favourable_Label,
    MAX(CASE WHEN l.Band = 'N' THEN CAST(l.LabelPct AS varchar(3)) + '%' END)    AS Neutral_Label,
    MAX(CASE WHEN l.Band = 'U' THEN CAST(l.LabelPct AS varchar(3)) + '%' END)    AS Unfavourable_Label,

    -- Funded volume ($)
    CAST(SUM(CASE WHEN l.Band = 'F' THEN l.FundedLoanAmt END) AS decimal(18, 2)) AS Favourable_FundedAmt,
    CAST(SUM(CASE WHEN l.Band = 'N' THEN l.FundedLoanAmt END) AS decimal(18, 2)) AS Neutral_FundedAmt,
    CAST(SUM(CASE WHEN l.Band = 'U' THEN l.FundedLoanAmt END) AS decimal(18, 2)) AS Unfavourable_FundedAmt,
    CAST(SUM(l.FundedLoanAmt) AS decimal(18, 2))                                 AS Total_FundedAmt,

    -- Funding clients and loans
    SUM(CASE WHEN l.Band = 'F' THEN l.Clients END)                               AS Favourable_Clients,
    SUM(CASE WHEN l.Band = 'N' THEN l.Clients END)                               AS Neutral_Clients,
    SUM(CASE WHEN l.Band = 'U' THEN l.Clients END)                               AS Unfavourable_Clients,
    SUM(l.Clients)                                                               AS Total_Clients,
    SUM(l.LoanCt)                                                                AS Total_LoanCt,

    -- Coverage: clients missing from the score table (shown as Neutral above)
    SUM(l.NotScoredClients)                                                      AS NotScored_Clients,
    CAST(SUM(l.NotScoredAmt) AS decimal(18, 2))                                  AS NotScored_FundedAmt,
    CAST(SUM(l.NotScoredAmt) / SUM(l.FundedLoanAmt) AS decimal(9, 6))            AS NotScored_Pct
FROM Labelled l
GROUP BY l.PeriodStart
ORDER BY l.PeriodStart;

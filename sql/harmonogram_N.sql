-- 1. Tabela dat generowana tylko w niezbędnym zakresie
WITH Tally AS (
    SELECT TOP (DATEDIFF(DAY, '2023-12-01', GETDATE()) + 1)
           ROW_NUMBER() OVER (ORDER BY (SELECT NULL)) - 1 AS n
    FROM sys.all_objects
),
MainDates AS (
    SELECT CAST(DATEADD(DAY, n, '2023-12-01') AS date) AS Data
    FROM Tally
),
-- 2. Pojazdy ograniczone już na wejściu
CTE_POJAZDY AS (
    SELECT ID_POJAZDU, LEFT(HIS_NR_POMOCNICZY, 4) AS HIS_NR_POMOCNICZY
    FROM [Nawigator].[rokos].[rok_pojazd_dane_aktualne]
    WHERE LEFT(HIS_NR_POMOCNICZY, 1) = 'C'
      AND LEFT(HIS_NR_POMOCNICZY, 4) <> 'Czyn'
      AND NADZOROWANY = 1
      --AND ARCHIWUM = 0
),
-- 3. CTE_PRAKA zoptymalizowana pod kątem filtrów
CTE_PRAKA AS (
    SELECT
           LEFT(P.AKTUALNY_NR_POMOCNICZY, 4) AS Pojazd,
           CAST(DATEADD(DAY, v.number, H.DT_OD) AS date) AS Data
    FROM [Nawigator].[rokos].[rok_v_harmonogram] H
    JOIN master..spt_values v 
         ON v.type = 'P' 
        AND v.number BETWEEN 0 AND DATEDIFF(DAY, H.DT_OD, H.DT_DO)
    JOIN [Nawigator].[rokos].[rok_pojazd] P 
         ON H.ID_POJAZDU = P.ID_POJAZDU
    WHERE (H.SYMBOL IN ('PRACA','PRACAX2','TECHNICZNY'))
      AND CAST(DATEADD(DAY, v.number, H.DT_OD) AS date) >= '2023-12-01'
      AND LEFT(P.AKTUALNY_NR_POMOCNICZY, 4) LIKE 'C%'
),
-- 4. Wynik główny, z lepszą obsługą NOT EXISTS
MainResult AS (
    SELECT 
        P.HIS_NR_POMOCNICZY AS Pojazd,
        md.Data,
        CASE WHEN H.SYMBOL IN ('PRACA','PRACAX2','TECHNICZNY') THEN 'PRACA' ELSE 'N' END AS Status,
        CONCAT(
             YEAR(md.Data),
             CASE WHEN MONTH(md.Data) < 10 THEN '-0' ELSE '-' END,
             MONTH(md.Data)
        ) AS [ROK-MIESIAC]
    FROM MainDates md
    CROSS JOIN CTE_POJAZDY P
    LEFT JOIN [Nawigator].[rokos].[rok_v_harmonogram] H 
        ON md.Data BETWEEN H.DT_OD AND H.DT_DO
       AND H.ID_POJAZDU = P.ID_POJAZDU
    LEFT JOIN CTE_PRAKA praca
        ON praca.Pojazd = P.HIS_NR_POMOCNICZY
       AND praca.Data = md.Data
    WHERE md.Data >= '2023-12-01'
      AND praca.Pojazd IS NULL
)
SELECT DISTINCT * FROM MainResult
--WHERE Pojazd = 'C124'
ORDER BY Pojazd, Data DESC
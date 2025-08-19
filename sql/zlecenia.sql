SELECT
VT.NUMER AS 'Nr pełny'
,p.HIS_NR_POMOCNICZY AS 'Nr pom. ciągnika'--zastępujemy niepotrzebną kolumnę 'Nr pom. ciągnika'
,VT.ZLECENIODAWCA AS 'Zleceniodawca'
,VT.PRZEWOZNIK AS 'Przewoźnik adres'
,CONVERT(varchar,VT.DT_PODJECIA,20) AS 'Podjęcie'
,convert(varchar,VT.DT_PODJECIA_RZECZYWISTA,20) AS 'Podjęcie rzeczywiste'
,convert(varchar,VT.DT_DOSTARCZENIA,20) AS 'Dostarczenie'
,convert(varchar,VT.DT_DOSTARCZENIA_RZECZYWISTA,20) AS 'Dostarczenie rzeczywiste'
,VT.TRASA AS 'Trasa'
,przes.ZALADUNEK_KOD_POCZTOWY AS 'Zał. kod pocztowy'
,przes.ROZLADUNEK_KOD_POCZTOWY AS 'Roz. kod pocztowy'
,CONCAT(przes.ZALADUNEK_KRAJ,LEFT(przes.ZALADUNEK_KOD_POCZTOWY,2),' ',przes.TRASA,' ',przes.ROZLADUNEK_KRAJ,LEFT(przes.ROZLADUNEK_KOD_POCZTOWY,2))  AS 'Kod trasy'
,VT.FRACHTY_ZAFAKTUROWANE AS 'Frachty zafakturowane'
,przes.ZALADUNEK_KRAJ AS 'Zał. kraj' 
,przes.ROZLADUNEK_KRAJ AS 'Roz. kraj'
,VT.REFERENCJA_PRZEWOZNIKA as 'Ref. przewoźnika *'
,VT.KIEROWCA1 as 'Kierowca 1'
,VT.KIEROWCA2 as 'Kierowca 2'
,VT.KM_PUSTE_ZLECENIODAWCY AS 'Km puste wg. zleceniodawcy'
,VT.KM_LADOWNE_ZLECENIODAWCY AS 'Km ład. wg. zleceniodawcy'
,VT.KM_PUSTE_ZLECENIODAWCY + VT.KM_LADOWNE_ZLECENIODAWCY AS 'Km zleceniodawcy'
,VTZ.KM_PUSTE_MAPA AS 'Km puste wg. mapy'
,VTZ.KM_LADOWNE_MAPA AS 'Km ład. wg. mapy'
,OA1.KM_MAPA AS 'Km wg. mapy suma'
,VT.KM_LICZNIK_PUSTE AS 'Kilometry puste wg licznika'
,VT.KM_LICZNIK AS 'Kilometry lad. wg licznika'
,VT.KM_PUSTE_RZECZ AS 'KM puste rzeczywiste'
,VT.KM_LADOWNE_RZECZ AS 'KM ład. rzeczywiste'
,CASE WHEN OA1.POCZATEK>= '20241201' THEN tunel.TUNEL ELSE '' END AS 'KM rzeczywiste'
,VT.NUMERY_PRZESYLEK AS 'Przesyłki'
,osoba.TRYB_PRACY_ZMIANOWEJ as 'System pracy'
,VT.OPIEKUN_CS AS 'Opiekun CS'
,CONCAT(DATEPART(YEAR, DATEADD(DAY, 4 - DATEPART(WEEKDAY, przes.DOSTARCZENIE_R_DATA), przes.DOSTARCZENIE_R_DATA)), 
        '-',FORMAT(DATEPART(ISO_WEEK, przes.DOSTARCZENIE_R_DATA), '00')) AS 'ROK-TYDZIEN PRZESYLKI'
,VT.HANDLOWIEC AS 'Opiekun handlowy' -- 
,VT.KOSZT_MYTA_EURO AS 'Myto na trasie EUR'
,VT.KOSZTY_BEZ_POZYCJI_PRZEWOZNEGO_EUR AS 'Koszty bez przewoźnego netto EUR'
,VT.UWAGI_SAMOCHOD AS 'Wymagania'
,VT.OPIS_SAMOCHODU AS 'Opis samochodu'
,VT.NACZEPA_POMOCNICZY AS 'Nr pom. naczepy'
,VT.SPEDYTOR AS 'Opiekun spedycyjny'
,VT.OPIEKUN_OPERACYJNY AS 'Opiekun operacyjny'
,VT.PRZYJMUJACY_ZLECENIE AS 'Przyjmujący zlecenie (opiekun)'
,P.GRUPA_POJAZDU as 'Grupa ciągnika'
,P2.GRUPA_POJAZDU as 'Grupa naczepy'
,przes.DOSTARCZENIE_R_DATA
,convert(varchar,POCZATEK,20) AS 'POCZATEK'
,convert(varchar,KONIEC,20) AS 'KONIEC'
,OA1.PRZEPINKA 
,OA1.OSKAR
,ISOYEAR+CASE WHEN ISOWEEK < 10 THEN '-0'+ISOWEEK ELSE '-'+ISOWEEK END AS 'ROK-TYDZIEN'
,ROK+CASE WHEN MIESIAC < 10 THEN '-0'+MIESIAC ELSE '-'+MIESIAC END AS 'ROK-MIESIĄC'
,kon.NR_ID AS 'Nip zleceniodawcy'
,CASE WHEN VT.PRZEWOZNE_EUR_NETTO <= 0 THEN VT.PRZEWOZNE_PLANOWANE_EUR ELSE VT.PRZEWOZNE_EUR_NETTO END AS 'PRZEWOŹNE'
,VTZ.PRZYCHOD_EUR AS 'FRACHT'
--,LEFT(P.HIS_NR_POMOCNICZY,4) as 'POJAZD'
,CASE WHEN len(p.HIS_NR_POMOCNICZY) = 0 THEN null ELSE LEFT(P.HIS_NR_POMOCNICZY,4) END AS POJAZD
,VT.KM_LICZNIK_PUSTE + VT.KM_LICZNIK AS 'KM LICZNIK'


/* TE TRZEBA GDZIEŚ UPCHNĄĆ
,VT.ZALADUNEK_KOD_POCZTOWY AS '(TRANSPORT)Zał. kod pocztowy'
,VT.ROZLADUNEK_KOD_POCZTOWY AS '(TRANSPORT)Roz. kod pocztowy'
,VT.KODTRASY AS '(TRANSPORT)Kod trasy'
,VT.ZALADUNEK_KRAJ AS '(TRANSPORT)Zał. kraj'
,VT.ROZLADUNEK_KRAJ AS '(TRANSPORT)Roz. kraj'
*/


/* do ewentualnego wykorzystania
,'' AS 'Fracht z walutą *' -- kolumna nieużywana
,'' AS 'Dokumenty sprzedaży' -- kolumna nieużywana
,VT.STAN AS 'Stan'
,kon.OPIEKUN AS 'Opiekun handlowy klienta'
,CONVERT(varchar,kon.DT_ZLECENIA_ZLECENIODAWCA_MIN,20) AS 'Data pierwszego zlecenia zleceniodawcy'
,CONVERT(varchar,kon.DT_ZLECENIA_ZLECENIODAWCA_MAX,20) AS 'Data ostatniego zlecenia zleceniodawcy'
,kod.Dostarczenie AS 'Data pierwszej realizacji trasy'
,CONCAT(year(kod.dostarczenie),'-',month(kod.dostarczenie)) AS 'MIESIAC PIERWSZEJ TRASY'*/


FROM [Nawigator].[spedycja].[spe_v_transport] VT WITH (NOLOCK) 
LEFT JOIN [Nawigator].[spedycja].[spe_v_transport_zestawienie] VTZ WITH (NOLOCK) ON VT.NR_ID = VTZ.NR_ID
LEFT JOIN [Nawigator].[spedycja].[spe_przesylka] przes WITH (NOLOCK) ON przes.NR_ID = VTZ.ID_PRZESYLKI
LEFT JOIN [Nawigator].[rokos].[rok_pojazd_dane_aktualne] P WITH (NOLOCK) ON P.ID_POJAZDU = VT.ID_CIAGNIKA
LEFT JOIN [Nawigator].[kontrahenci].[kon_v_kontrahent] kon ON kon.NR_ID = VTZ.ID_ZLECENIODAWCY
LEFT JOIN [Nawigator].[rokos].[rok_pojazd_dane_aktualne] P2 WITH (NOLOCK) ON P2.ID_POJAZDU = VT.ID_NACZEPY
LEFT JOIN [Nawigator].[rokos].[rok_v_osoba] osoba ON osoba.NR_ID = VT.ID_KIEROWCY1
-- LEFT JOIN [Nawigator].[kontrahenci].[kon_v_kontrahent] kon ON CONCAT(kon.NIP_PREFIKS,kon.NIP) = VT.ZLECENIODAWCA_NIP
LEFT JOIN (
SELECT CONCAT(VT.ZLECENIODAWCA_NIP,VT.KODTRASY) AS 'Unikatowy kod trasy klienta'
		,CONVERT(varchar,MIN(VT.DT_DOSTARCZENIA_RZECZYWISTA),20) AS 'Dostarczenie'
		,NUMER
		FROM [Nawigator].[spedycja].[spe_v_transport] VT
		GROUP BY NUMER,CONCAT(VT.ZLECENIODAWCA_NIP,VT.KODTRASY)
		) AS kod on kod.NUMER = VT.NUMER
LEFT JOIN (
SELECT ID_TRANSPORTU
		,NAZWA_KOSZTU
		,SUM(CENA_EUR) as koszt
		,COUNT(*) as ilosc
		,'TUNEL' as TUNEL
  FROM [Nawigator].[koszty].[kos_koszt_pozycja]
  WHERE (NAZWA_KOSZTU LIKE '%frejus%' OR NAZWA_KOSZTU LIKE '%mont b%')
  AND ID_TRANSPORTU IS NOT NULL
  AND DT_UTWORZENIA >= '2024-12-01'
  GROUP BY ID_TRANSPORTU, NAZWA_KOSZTU ) as tunel on tunel.ID_TRANSPORTU = VT.NR_ID
OUTER APPLY (SELECT
CASE WHEN VT.DT_PODJECIA_RZECZYWISTA IS NOT NULL THEN VT.DT_PODJECIA_RZECZYWISTA ELSE VT.DT_PODJECIA END AS POCZATEK
,CASE WHEN VT.DT_DOSTARCZENIA_RZECZYWISTA IS NOT NULL THEN VT.DT_DOSTARCZENIA_RZECZYWISTA ELSE VT.DT_DOSTARCZENIA END AS KONIEC
,CASE WHEN len(p.HIS_NR_POMOCNICZY) = 0 THEN null ELSE LEFT(P.HIS_NR_POMOCNICZY,4) END AS POJAZD
,VT.KM_LICZNIK+VT.KM_LICZNIK_PUSTE AS KM_LICZNIK
,VTZ.KM_PUSTE_MAPA + VTZ.KM_LADOWNE_MAPA AS KM_MAPA
,CASE WHEN P.HIS_NR_REJESTRACYJNY <> OSTATNI_ROZLADUNEK_REJ_POJAZDU THEN 'przepinka' ELSE '' END AS 'PRZEPINKA'
,CASE WHEN VT.ID_RODZAJU IN (100000007, 100000487, 100000488, 100000483) THEN 'OSKAR' ELSE '' END AS 'OSKAR'
) OA1
OUTER APPLY (SELECT 
CAST(YEAR(OA1.KONIEC) AS VARCHAR) AS ROK
,CAST(MONTH(OA1.KONIEC) AS VARCHAR) AS MIESIAC
,CAST((YEAR(DATEADD(day, 26 - DATEPART(isoww, OA1.KONIEC), OA1.KONIEC))) AS VARCHAR) AS ISOYEAR
,CAST(DATEPART(ISO_WEEK, OA1.KONIEC) AS VARCHAR) AS ISOWEEK
) OA2

WHERE
VT.ANULOWANO = 0 -- bez zleceń anulowanych
AND VT.STAN <> 0 -- tylko zatwierdzone zlecenia
AND (LEFT(P.HIS_NR_POMOCNICZY,4) NOT IN ('TREN','CZYN') OR LEFT(P.HIS_NR_POMOCNICZY,4) IS NULL) -- ograniczenie do floty własnej dla pojazdów od C001 do C357
AND OA1.POCZATEK IS NOT NULL -- zlecenia, gdzie jest data załadunku rzeczywista lub planowana
AND OA1.KONIEC IS NOT NULL -- zlecenia, gdzie jest data rozładunku rzeczywista
--AND OA2.ROK >= 2024 
AND OA1.KONIEC>= '20241201'
AND OA1.KONIEC < GETDATE()+7
--AND OA1.KONIEC>= '20231201'
--AND OA1.KONIEC < '20250115'
--AND VT.DT_DOSTARCZENIA_RZECZYWISTA IS NOT NULL
--AND VT.NUMERY_PRZESYLEK = 'POT/603/2024'
--AND LEFT(P.HIS_NR_POMOCNICZY,4) IN ('C010')
--AND OA2.MIESIAC IN (10,11) -- ograniczenie zakresu (dowolnie do modyfikacji)
--AND VT.ID_RODZAJU NOT IN (100000007, 100000487, 100000488, 100000483)
--AND VT.NUMER = '1721/04/2025/LT' -- w razie potrzeby sprawdzania poszczególnych zleceń
ORDER BY LEFT(P.HIS_NR_POMOCNICZY,4) ASC, OA1.KONIEC DESC
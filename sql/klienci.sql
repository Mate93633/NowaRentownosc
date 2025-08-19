SELECT NAZWA as Klient
       ,CASE WHEN kon.TYP_KLIENTA LIKE '%TARGI%' THEN 'Targi'
	  WHEN kon.TYP_KLIENTA LIKE '%WSPÓŁPRACA%' THEN 'Współpraca'
	  WHEN kon.TYP_KLIENTA LIKE '%GIEŁDA%' THEN 'Giełda'
	  WHEN (kon.TYP_KLIENTA LIKE '%Klienci%' AND kon.TYP_KLIENTA NOT LIKE '%TARGI%') THEN 'Klient bezpośredni'
	  ELSE null END as 'Typ'
        ,NR_ID as NIP
  FROM [Nawigator].[kontrahenci].[kon_v_kontrahent] kon
  WHERE ARCHIWUM = 0
  AND (TYP_KLIENTA LIKE '%TARGI%' OR TYP_KLIENTA LIKE '%WSPÓŁPRACA%' OR TYP_KLIENTA LIKE '%GIEŁDA%' OR TYP_KLIENTA LIKE '%Klienci%')
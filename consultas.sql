-- nombre: 01_cabeceras_pedidos_internos_pharma
SELECT *
FROM FICHTECN.FIC_CABEPEIN CABEPEIN
LEFT JOIN FICHTECN.FIC_HPIGESTI PIGESTI ON
    PIGESTI.EMPRESA = CABEPEIN.EMPRESA AND
    PIGESTI.NUMEPEDI = CABEPEIN.NUMEPEDI
WHERE CABEPEIN.EMPRESA = '10'
  AND CABEPEIN.FEC_ALTA < %1 -- (dd/mm/yyyy)

-- nombre: 01_cabeceras_pedidos_internos_manviel
SELECT *
FROM FICHTECN.FIC_CABEPEIN CABEPEIN
LEFT JOIN FICHTECN.FIC_HPIGESTI PIGESTI ON
    PIGESTI.EMPRESA = CABEPEIN.EMPRESA AND
    PIGESTI.NUMEPEDI = CABEPEIN.NUMEPEDI
WHERE CABEPEIN.EMPRESA = '05'
  AND CABEPEIN.FEC_ALTA < %1 -- (dd/mm/yyyy)

-- nombre: 02_estructuras_pedidos_internos_pharma
SELECT *
FROM FICHTECN.FIC_HPICAEST C
JOIN FICHTECN.FIC_HPILIEST L ON
    L.EMPRESA = C.EMPRESA AND
    L.NUMEPEDI = C.NUMEPEDI AND
    L.NUMEESTR = C.NUMEESTR
WHERE L.TIP_ARES NOT IN ('R','U')
     AND C.EMPRESA = '10'
     AND C.FEC_ALTA < %1 -- (dd/mm/yyyy)

-- nombre: 02_estructuras_pedidos_internos_manviel
SELECT *
FROM FICHTECN.FIC_HPICAEST C
JOIN FICHTECN.FIC_HPILIEST L ON
    L.EMPRESA = C.EMPRESA AND
    L.NUMEPEDI = C.NUMEPEDI AND
    L.NUMEESTR = C.NUMEESTR
WHERE L.TIP_ARES NOT IN ('R','U')
     AND C.EMPRESA = '05'
     AND C.FEC_ALTA < %1 -- (dd/mm/yyyy)

-- nombre: 03_planes_corte_pedidos_internos_pharma
SELECT *
FROM FICHTECN.FIC_HPICORTE
WHERE EMPRESA = '10'
      AND FEC_ALTA < %1 -- (dd/mm/yyyy)

-- nombre: 03_planes_corte_pedidos_internos_manviel
SELECT *
FROM FICHTECN.FIC_HPICORTE
WHERE EMPRESA = '05'
      AND FEC_ALTA < %1 -- (dd/mm/yyyy)

-- nombre: 04_otts_pedidos_internos_cabeceras_pharma
SELECT *
FROM FICHTECN.FIC_CABEOTTE
WHERE EMPRESA = '10' AND COD_ARTI = 'PRODORTI'
  AND FEC_ALTA < %1 -- (dd/mm/yyyy)

-- nombre: 04_otts_pedidos_internos_cabeceras_manviel
SELECT *
FROM FICHTECN.FIC_CABEOTTE
WHERE EMPRESA = '05' AND COD_ARTI = 'PRODORTI'
  AND FEC_ALTA < %1 -- (dd/mm/yyyy)

-- nombre: 05_otts_pedidos_internos_lineas_pharma
SELECT *
FROM FICHTECN.FIC_LINEOTTE L
WHERE L.NUMERO IN 
    (
        SELECT T.NUMERO
        FROM FICHTECN.FIC_CABEOTTE T
        WHERE T.EMPRESA = '10' AND T.COD_ARTI = 'PRODORTI'
          AND T.FEC_ALTA < %1 -- (dd/mm/yyyy)
    )
AND L.TIP_ARES <> 'R'
AND L.EMPRESA = '10'

-- nombre: 05_otts_pedidos_internos_lineas_manviel
SELECT *
FROM FICHTECN.FIC_LINEOTTE L
WHERE L.NUMERO IN
    (
        SELECT T.NUMERO
        FROM FICHTECN.FIC_CABEOTTE T
        WHERE T.EMPRESA = '05' AND T.COD_ARTI = 'PRODORTI'
          AND T.FEC_ALTA < %1 -- (dd/mm/yyyy)
    )
AND L.TIP_ARES <> 'R'
AND L.EMPRESA = '05'

-- nombre: 06_ots_pedidos_internos_cabeceras_pharma
SELECT *
FROM FICHTECN.FIC_CABEOTRE
WHERE EMPRESA = '10' AND COD_ARTI = 'PRODORTI'
  AND FEC_ALTA < %1 -- (dd/mm/yyyy)

-- nombre: 06_ots_pedidos_internos_cabeceras_manviel
SELECT *
FROM FICHTECN.FIC_CABEOTRE
WHERE EMPRESA = '05' AND COD_ARTI = 'PRODORTI'
    AND FEC_ALTA < %1 -- (dd/mm/yyyy)

-- nombre: 07_ots_pedidos_internos_lineas_pharma
SELECT *
FROM FICHTECN.FIC_LINEOTRE L
WHERE L.NUMERO IN 
    (
        SELECT T.NUMERO
        FROM FICHTECN.FIC_CABEOTRE T
        WHERE T.EMPRESA = '10' AND T.COD_ARTI = 'PRODORTI'
            AND T.FEC_ALTA < %1 -- (dd/mm/yyyy)
    )
AND L.TIP_ARES <> 'R'
AND L.EMPRESA = '10'

-- nombre: 07_ots_pedidos_internos_lineas_manviel
SELECT *
FROM FICHTECN.FIC_LINEOTRE L
WHERE L.NUMERO IN 
    (
        SELECT T.NUMERO
        FROM FICHTECN.FIC_CABEOTRE T
        WHERE T.EMPRESA = '05' AND T.COD_ARTI = 'PRODORTI'
            AND T.FEC_ALTA < %1 -- (dd/mm/yyyy)
    )
AND L.TIP_ARES <> 'R'
AND L.EMPRESA = '05'

-- nombre: 08_cortes_personalizados_ott_cabeceras_pharma
SELECT *
FROM FICHTECN.FIC_CABEPRCO C
WHERE C.NUMERO IN 
    (
        SELECT T.NUMERO
        FROM FICHTECN.FIC_CABEOTTE T
        WHERE T.EMPRESA = '10' AND T.COD_ARTI = 'PRODORTI'
          AND T.FEC_ALTA < %1 -- (dd/mm/yyyy)
    )
AND C.EMPRESA = '10'

-- nombre: 08_cortes_personalizados_ott_cabeceras_manviel
SELECT *
FROM FICHTECN.FIC_CABEPRCO C
WHERE C.NUMERO IN 
    (
        SELECT T.NUMERO
        FROM FICHTECN.FIC_CABEOTTE T
        WHERE T.EMPRESA = '05' AND T.COD_ARTI = 'PRODORTI'
            AND T.FEC_ALTA < %1 -- (dd/mm/yyyy)
    )
AND C.EMPRESA = '05'

-- nombre: 09_cortes_personalizados_ott_lineas_pharma
SELECT *
FROM FICHTECN.FIC_LINEPRCO L
WHERE L.NUMERO IN (
    SELECT C.NUMERO
    FROM FICHTECN.FIC_CABEPRCO C
    WHERE C.NUMERO IN 
        (
            SELECT T.NUMERO
            FROM FICHTECN.FIC_CABEOTTE T
            WHERE T.EMPRESA = '10' AND T.COD_ARTI = 'PRODORTI'
              AND T.FEC_ALTA < %1 -- (dd/mm/yyyy)
        )
    AND C.EMPRESA = '10'
)
AND L.EMPRESA = '10'

-- nombre: 09_cortes_personalizados_ott_lineas_manviel
SELECT *
FROM FICHTECN.FIC_LINEPRCO L
WHERE L.NUMERO IN (
    SELECT C.NUMERO
    FROM FICHTECN.FIC_CABEPRCO C
    WHERE C.NUMERO IN 
        (
            SELECT T.NUMERO
            FROM FICHTECN.FIC_CABEOTTE T
            WHERE T.EMPRESA = '05' AND T.COD_ARTI = 'PRODORTI'
              AND T.FEC_ALTA < %1 -- (dd/mm/yyyy)
        )
    AND C.EMPRESA = '05'
)
AND L.EMPRESA = '05'


-- nombre: 10_cortes_personalizados_ot_cabeceras_pharma
SELECT *
FROM FICHTECN.FIC_CAPCORTR C
WHERE C.NUMERO IN 
    (
        SELECT T.NUMERO
        FROM FICHTECN.FIC_CABEOTRE T
        WHERE T.EMPRESA = '10' AND T.COD_ARTI = 'PRODORTI'
            AND T.FEC_ALTA < %1 -- (dd/mm/yyyy)
    )

-- nombre: 10_cortes_personalizados_ot_cabeceras_manviel
SELECT *
FROM FICHTECN.FIC_CAPCORTR C
WHERE C.NUMERO IN 
    (
        SELECT T.NUMERO
        FROM FICHTECN.FIC_CABEOTRE T
        WHERE T.EMPRESA = '05' AND T.COD_ARTI = 'PRODORTI'
            AND T.FEC_ALTA < %1 -- (dd/mm/yyyy)
    )


-- nombre: 11_cortes_personalizados_ot_lineas_pharma
SELECT *
FROM FICHTECN.FIC_LIPCORTR L
WHERE L.NUMERO IN (
    SELECT C.NUMERO
    FROM FICHTECN.FIC_CAPCORTR C
    WHERE C.NUMERO IN 
        (
            SELECT T.NUMERO
            FROM FICHTECN.FIC_CABEOTRE T
            WHERE T.EMPRESA = '10' AND T.COD_ARTI = 'PRODORTI'
                AND T.FEC_ALTA < %1 -- (dd/mm/yyyy)
        )
    AND C.EMPRESA = '10'
)
AND L.EMPRESA = '10'

-- nombre: 11_cortes_personalizados_ot_lineas_manviel
SELECT *
FROM FICHTECN.FIC_LIPCORTR L
WHERE L.NUMERO IN (
    SELECT C.NUMERO
    FROM FICHTECN.FIC_CAPCORTR C
    WHERE C.NUMERO IN 
        (
            SELECT T.NUMERO
            FROM FICHTECN.FIC_CABEOTRE T
            WHERE T.EMPRESA = '05' AND T.COD_ARTI = 'PRODORTI'
                AND T.FEC_ALTA < %1 -- (dd/mm/yyyy)
        )
    AND C.EMPRESA = '05'
)
AND L.EMPRESA = '05'

-- nombre: 12_lotes_ordenes_trabajo_teoricas_pharma
SELECT *
FROM FICHTECN.FIC_ASLOOTTE LOT

WHERE LOT.NUMERO IN 
    (SELECT CAB.NUMERO
     FROM FICHTECN.FIC_CABEOTTE CAB
     WHERE CAB.EMPRESA = '10' AND CAB.COD_ARTI = 'PRODORTI' AND ANNO >2017
     AND CAB.FEC_ALTA < %1 -- (dd/mm/yyyy
    )
    AND LOT.EMPRESA = '10';

-- nombre: 12_lotes_ordenes_trabajo_teoricas_manviel
SELECT *
FROM FICHTECN.FIC_ASLOOTTE LOT

WHERE LOT.NUMERO IN 
    (SELECT CAB.NUMERO
     FROM FICHTECN.FIC_CABEOTTE CAB
     WHERE CAB.EMPRESA = '05' AND CAB.COD_ARTI = 'PRODORTI' AND ANNO >2017
        AND CAB.FEC_ALTA < %1 -- (dd/mm/yyyy
    )
    AND LOT.EMPRESA = '05';

-- nombre: 13_lotes_ordenes_trabajo_reales_pharma
SELECT *
FROM FICHTECN.FIC_ASLOOTRE LOT

WHERE LOT.NUMERO IN 
    (SELECT CAB.NUMERO
     FROM FICHTECN.FIC_CABEOTRE CAB
     WHERE CAB.EMPRESA = '10' AND CAB.COD_ARTI = 'PRODORTI' AND CAB.SITUACIO <> 'C'
    )
    AND LOT.EMPRESA = '10'
    AND LOT.FEC_ALTA < %1 -- (dd/mm/yyyy);

-- nombre: 13_lotes_ordenes_trabajo_reales_manviel
SELECT *
FROM FICHTECN.FIC_ASLOOTRE LOT

WHERE LOT.NUMERO IN 
    (SELECT CAB.NUMERO
     FROM FICHTECN.FIC_CABEOTRE CAB
     WHERE CAB.EMPRESA = '05' AND CAB.COD_ARTI = 'PRODORTI' AND CAB.SITUACIO <> 'C'
    )
    AND LOT.EMPRESA = '05'
    AND LOT.FEC_ALTA < %1 -- (dd/mm/yyyy);

-- nombre: 14_observaciones_partes_trabajo_pharma
SELECT *
FROM FICHTECN.FIC_OBSEOTRE OBS

WHERE OBS.NUMERO IN 
    (
        SELECT NUMERO
        FROM FICHTECN.FIC_CABEOTTE
        WHERE EMPRESA = '10' AND COD_ARTI = 'PRODORTI'
          AND FEC_ALTA < %1 -- (dd/mm/yyyy
    )
    AND OBS.EMPRESA = '10';

-- nombre: 14_observaciones_partes_trabajo_manviel
SELECT *
FROM FICHTECN.FIC_OBSEOTRE OBS
WHERE OBS.NUMERO IN 
    (
        SELECT NUMERO
        FROM FICHTECN.FIC_CABEOTTE
        WHERE EMPRESA = '05' AND COD_ARTI = 'PRODORTI'
            AND FEC_ALTA < %1 -- (dd/mm/yyyy
    )
    AND OBS.EMPRESA = '05';

---- nombre: 15_fichas_tecnicas_semielaborados_pharma
--SELECT *
--FROM FICHTECN.FIC_SEGESTI
--WHERE EMPRESA = '10'
-- AND FEC_ALTA < %1 -- (dd/mm/yyyy)
--
---- nombre: 15_fichas_tecnicas_semielaborados_manviel
--SELECT *
--FROM FICHTECN.FIC_SEGESTI
--WHERE EMPRESA = '05'
--    AND FEC_ALTA < %1 -- (dd/mm/yyyy)

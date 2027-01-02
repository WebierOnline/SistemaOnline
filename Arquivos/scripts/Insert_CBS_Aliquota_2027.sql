/***************************
PROJETO...: Online.Info
DESCRICAO.: CBS de 2027 = 10,4% (Ato Conjunto RFB/CGIBS n. 29/2026: referencia 10,5% menos 0,1 ponto percentual,
            salvo se lei especifica fixar outra). Vigencia 01/01/2027 a 31/12/2027 em CBS_Aliquota (script 168).
            O IBS 2027/2028 (0,05% UF + 0,05% municipio) ja foi inserido pelo script 168.
DATA......: 2027-01
***************************/
-- Idempotente: se ja houver regra de CBS com inicio em 01/01/2027 (manual ou da nuvem), nao mexe nela.
IF OBJECT_ID('dbo.CBS_Aliquota') IS NOT NULL
BEGIN
    UPDATE CBS_Aliquota SET dFimVig = '20261231'
    WHERE dIniVig < '20270101' AND (dFimVig IS NULL OR dFimVig >= '20270101')

    IF NOT EXISTS (SELECT 1 FROM CBS_Aliquota WHERE dIniVig = '20270101')
        INSERT INTO CBS_Aliquota (CBSpAliq, dIniVig, dFimVig, Obs)
        VALUES (10.4, '20270101', '20271231', 'Ato Conjunto RFB/CGIBS 29/2026: 10,5% menos 0,1 ponto percentual')
END
GO

IF OBJECT_ID('dbo.AplicarAliquotasReforma') IS NOT NULL
    EXEC dbo.AplicarAliquotasReforma
GO

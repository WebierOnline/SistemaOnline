-- Fatura: remove copias exatas, renumera repetidas restantes e cria chave primaria em COD_FATURA
-- SQL Server 2008. Idempotente. FACA BACKUP DO BANCO ANTES DE RODAR.
-- Rodar no banco Cyber_Base.
SET NOCOUNT ON;

BEGIN TRY
    BEGIN TRANSACTION;

    -- 0) guarda copia das faturas com numero repetido (so cria a tabela se ainda nao existe)
    IF OBJECT_ID('dbo.FATURA_DUP_BKP') IS NULL
        SELECT * INTO dbo.FATURA_DUP_BKP FROM dbo.FATURA
        WHERE COD_FATURA IN (SELECT COD_FATURA FROM dbo.FATURA GROUP BY COD_FATURA HAVING COUNT(*) > 1);

    -- 1) apaga copias EXATAS (mesmos dados nas colunas principais), mantendo uma de cada
    ;WITH X AS (
        SELECT ROW_NUMBER() OVER (
                   PARTITION BY COD_FATURA, COD_LOCATARIO, PROPRIETARIO, NOME, RUA, NUM, BAIRRO, DATA_LEITURA,
                                LEITURA_INICIAL, LEITURA_FINAL, CONSUMO, VALOR_NORMAL, VENCIMENTO, VALOR_TOTAL,
                                TAXA_SERVICO, TAXA_HIDROMETRO, TAXA_RELIGACAO, TAXA_DESLIGAMENTO, MULTA, JUROS,
                                STATUS, STATUS_MARCADA, PAGAMENTO
                   ORDER BY (SELECT 0)) AS RN
        FROM dbo.FATURA
        WHERE COD_FATURA IN (SELECT COD_FATURA FROM dbo.FATURA GROUP BY COD_FATURA HAVING COUNT(*) > 1)
    )
    DELETE FROM X WHERE RN > 1;

    -- 2) se ainda sobrou numero repetido (registros diferentes), renumera os excedentes
    DECLARE @max INT;
    SELECT @max = ISNULL(MAX(COD_FATURA), 0) FROM dbo.FATURA;
    ;WITH D1 AS (
        SELECT COD_FATURA, DATA_LEITURA,
               ROW_NUMBER() OVER (PARTITION BY COD_FATURA ORDER BY DATA_LEITURA) AS RN
        FROM dbo.FATURA
        WHERE COD_FATURA IN (SELECT COD_FATURA FROM dbo.FATURA GROUP BY COD_FATURA HAVING COUNT(*) > 1)
    ), D2 AS (
        SELECT COD_FATURA, @max + ROW_NUMBER() OVER (ORDER BY COD_FATURA, DATA_LEITURA) AS NOVO
        FROM D1 WHERE RN > 1
    )
    UPDATE D2 SET COD_FATURA = NOVO;

    -- 3) COD_FATURA obrigatorio + chave primaria (EXEC: o PK so compila depois que a coluna virou NOT NULL)
    IF EXISTS (SELECT 1 FROM dbo.FATURA WHERE COD_FATURA IS NULL)
        RAISERROR('Existem faturas com COD_FATURA nulo. Corrija antes de criar a chave.', 16, 1);

    IF EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.FATURA') AND name = 'COD_FATURA' AND is_nullable = 1)
        EXEC('ALTER TABLE dbo.FATURA ALTER COLUMN COD_FATURA INT NOT NULL');

    IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('dbo.FATURA') AND is_primary_key = 1)
        EXEC('ALTER TABLE dbo.FATURA ADD CONSTRAINT PK_FATURA PRIMARY KEY CLUSTERED (COD_FATURA)');

    COMMIT TRANSACTION;
    PRINT 'Fatura: chave primaria OK.';
END TRY
BEGIN CATCH
    IF @@TRANCOUNT > 0 ROLLBACK TRANSACTION;
    PRINT 'ERRO (nada foi alterado): ' + ERROR_MESSAGE();
END CATCH

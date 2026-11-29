-- Tarifas e taxas da fatura de agua (com data de vigencia).
-- A fatura usa a linha de VIGENCIA mais recente que ja comecou (VIGENCIA <= data).
-- SQL Server 2008. Idempotente. Rodar no banco Cyber_Base.
SET NOCOUNT ON;

IF OBJECT_ID('dbo.FATURA_TARIFA') IS NULL
BEGIN
    CREATE TABLE dbo.FATURA_TARIFA (
        CODIGO          INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_FATURA_TARIFA PRIMARY KEY,
        VIGENCIA        DATETIME      NOT NULL,                       -- vale a partir desta data
        LIMITE_M3       INT           NOT NULL DEFAULT 10,            -- consumo minimo (m3 cobrados mesmo sem consumo)
        PF_ATE          DECIMAL(10,2) NOT NULL DEFAULT 0,             -- pessoa fisica: R$/m3 ate o limite
        PF_ACIMA        DECIMAL(10,2) NOT NULL DEFAULT 0,             -- pessoa fisica: R$/m3 acima do limite
        PJ_ATE          DECIMAL(10,2) NOT NULL DEFAULT 0,             -- pessoa juridica: R$/m3 ate o limite
        PJ_ACIMA        DECIMAL(10,2) NOT NULL DEFAULT 0,             -- pessoa juridica: R$/m3 acima do limite
        TX_HIDROMETRO   DECIMAL(10,2) NOT NULL DEFAULT 0,
        TX_RELIGACAO    DECIMAL(10,2) NOT NULL DEFAULT 0,
        TX_DESLIGAMENTO DECIMAL(10,2) NOT NULL DEFAULT 0,
        MULTA_PERC      DECIMAL(6,3)  NOT NULL DEFAULT 0,             -- multa por atraso (% do total)
        JUROS_DIA_PERC  DECIMAL(6,3)  NOT NULL DEFAULT 0,             -- juros por dia de atraso (% do total)
        DIA_VENCIMENTO  INT           NOT NULL DEFAULT 10,            -- dia do vencimento
        DIA_CORTE       INT           NOT NULL DEFAULT 5,             -- leitura depois deste dia vence no mes seguinte
        DATA_CADASTRO   DATETIME      NOT NULL DEFAULT GETDATE()
    );
END

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('dbo.FATURA_TARIFA') AND name = 'UX_FATURA_TARIFA_VIGENCIA')
    EXEC('CREATE UNIQUE INDEX UX_FATURA_TARIFA_VIGENCIA ON dbo.FATURA_TARIFA (VIGENCIA)');

-- carga inicial com os valores que estavam fixos no sistema (so se a tabela estiver vazia)
IF NOT EXISTS (SELECT 1 FROM dbo.FATURA_TARIFA)
    EXEC('INSERT INTO dbo.FATURA_TARIFA (VIGENCIA, LIMITE_M3, PF_ATE, PF_ACIMA, PJ_ATE, PJ_ACIMA, TX_HIDROMETRO, TX_RELIGACAO, TX_DESLIGAMENTO, MULTA_PERC, JUROS_DIA_PERC, DIA_VENCIMENTO, DIA_CORTE)
          VALUES (''20200101'', 10, 6.00, 6.50, 7.00, 7.50, 56.00, 10.00, 10.00, 2, 0.2, 10, 5)');

PRINT 'FATURA_TARIFA OK.';

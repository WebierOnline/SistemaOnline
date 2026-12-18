-- Etiquetas de gondola (Online Commerce > Impressoes > Etiquetas de Gondola).
-- Modelos de etiqueta: tamanho, dpi, linguagem da impressora (por enquanto ZPL) e margens de ajuste.
-- A impressora escolhida fica gravada em cada computador (registro do Windows), nao aqui.
IF OBJECT_ID('dbo.Etiquetas_Modelos', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.Etiquetas_Modelos (
        codigo          INT IDENTITY(1,1) NOT NULL CONSTRAINT PK_Etiquetas_Modelos PRIMARY KEY,
        descricao       VARCHAR(60)  NOT NULL,
        largura_mm      DECIMAL(6,2) NOT NULL,
        altura_mm       DECIMAL(6,2) NOT NULL,
        linguagem       VARCHAR(10)  NOT NULL CONSTRAINT DF_Etiquetas_Modelos_linguagem DEFAULT 'ZPL',
        dpi             INT          NOT NULL CONSTRAINT DF_Etiquetas_Modelos_dpi DEFAULT 203,
        margem_esq_mm   DECIMAL(6,2) NOT NULL CONSTRAINT DF_Etiquetas_Modelos_mesq DEFAULT 0,
        margem_topo_mm  DECIMAL(6,2) NOT NULL CONSTRAINT DF_Etiquetas_Modelos_mtopo DEFAULT 0,
        ativo           BIT          NOT NULL CONSTRAINT DF_Etiquetas_Modelos_ativo DEFAULT 1
    );
END
GO
IF NOT EXISTS (SELECT 1 FROM dbo.Etiquetas_Modelos WHERE largura_mm = 108 AND altura_mm = 25 AND linguagem = 'ZPL')
    INSERT INTO dbo.Etiquetas_Modelos (descricao, largura_mm, altura_mm, linguagem, dpi)
    VALUES ('Gondola 108 x 25 mm (Elgin L42 Pro Full / ZPL)', 108, 25, 'ZPL', 203);
GO

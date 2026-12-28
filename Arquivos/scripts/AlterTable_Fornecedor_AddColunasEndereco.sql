-- Cria em fornecedor as colunas que a importacao de XML e o cadastro gravam,
-- em bancos antigos que nao as tem (erro "Nome de coluna 'Complemento' invalido").
IF COL_LENGTH('fornecedor', 'Numero') IS NULL
    ALTER TABLE fornecedor ADD Numero INT NOT NULL CONSTRAINT DF_fornecedor_Numero DEFAULT (0);
GO
IF COL_LENGTH('fornecedor', 'CodigoIBGE') IS NULL
    ALTER TABLE fornecedor ADD CodigoIBGE INT NOT NULL CONSTRAINT DF_fornecedor_CodigoIBGE DEFAULT (0);
GO
IF COL_LENGTH('fornecedor', 'Complemento') IS NULL
    ALTER TABLE fornecedor ADD Complemento NVARCHAR(100) NULL CONSTRAINT DF_fornecedor_Complemento DEFAULT ('') WITH VALUES;
GO
IF COL_LENGTH('fornecedor', 'TipoContribuinte') IS NULL
    ALTER TABLE fornecedor ADD TipoContribuinte INT NOT NULL CONSTRAINT DF_fornecedor_TipoContribuinte DEFAULT (1);
GO
IF COL_LENGTH('fornecedor', 'SN') IS NULL
    ALTER TABLE fornecedor ADD SN BIT NOT NULL CONSTRAINT DF_fornecedor_SN DEFAULT (0);
GO

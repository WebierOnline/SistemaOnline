-- Cadastros antigos de cliente/fornecedor sem numero no endereco eram salvos com numero = 0 (campo numero e INT NOT NULL,
-- entao "vazio" nao existe no banco). Depois que surgiu o campo SN (script 104), a NFe/NFCe so imprime "S/N" quando SN = 1;
-- com SN = 0 e numero = 0 sairia "0" no endereco. Este script marca SN = 1 em todo cadastro com numero = 0.
-- Idempotente: so atualiza quem ainda esta com SN = 0.
IF EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('cliente') AND name = 'SN')
    UPDATE dbo.cliente SET SN = 1, Numero = 0 WHERE ISNULL(Numero, 0) = 0 AND ISNULL(SN, 0) = 0;
GO

IF EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('fornecedor') AND name = 'SN')
    UPDATE dbo.fornecedor SET SN = 1, Numero = 0 WHERE ISNULL(Numero, 0) = 0 AND ISNULL(SN, 0) = 0;
GO

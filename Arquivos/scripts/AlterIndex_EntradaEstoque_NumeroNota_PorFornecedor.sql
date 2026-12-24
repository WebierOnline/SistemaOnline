-- EntradaEstoque: o indice unico EENumeroNota era (NumeroNota, SerieNF), sem o fornecedor.
-- Numero de NF-e so e unico por emitente: dois fornecedores podem ter a nota 59795 serie 1,
-- e a segunda importacao do XML falhava por chave duplicada (erro engolido: "importada com sucesso"
-- e depois "nenhum registro foi criado").
-- Passa a ser unico por (NumeroNota, SerieNF, CNPJ_CPF). Idempotente: so mexe se o indice ainda estiver no formato antigo.
IF EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('EntradaEstoque') AND name = 'EENumeroNota')
   AND NOT EXISTS (SELECT 1 FROM sys.index_columns ic JOIN sys.indexes i ON i.object_id = ic.object_id AND i.index_id = ic.index_id
                   JOIN sys.columns c ON c.object_id = ic.object_id AND c.column_id = ic.column_id
                   WHERE i.object_id = OBJECT_ID('EntradaEstoque') AND i.name = 'EENumeroNota' AND c.name = 'CNPJ_CPF')
BEGIN
    DROP INDEX EENumeroNota ON EntradaEstoque;
    IF EXISTS (SELECT 1 FROM EntradaEstoque GROUP BY NumeroNota, SerieNF, CNPJ_CPF HAVING COUNT(*) > 1)
    BEGIN
        EXEC('CREATE INDEX EENumeroNota ON EntradaEstoque (NumeroNota, SerieNF, CNPJ_CPF)');
        PRINT 'Aviso: ja existiam notas repetidas por fornecedor; indice EENumeroNota recriado SEM unicidade.';
    END
    ELSE
        EXEC('CREATE UNIQUE INDEX EENumeroNota ON EntradaEstoque (NumeroNota, SerieNF, CNPJ_CPF)');
END
ELSE IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('EntradaEstoque') AND name = 'EENumeroNota')
BEGIN
    EXEC('CREATE INDEX EENumeroNota ON EntradaEstoque (NumeroNota, SerieNF, CNPJ_CPF)');
END
GO

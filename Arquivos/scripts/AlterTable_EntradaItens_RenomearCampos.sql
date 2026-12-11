-- Renomeia e ajusta tipos de 4 campos em produtos_entrada_itens
-- para ficar igual aos campos correspondentes em EntradaEstoqueItens

-- 1. Renomear CODIGO_PRODUTO -> CodigoProduto (int permanece igual)
IF EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('produtos_entrada_itens') AND name = 'CODIGO_PRODUTO')
   AND NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('produtos_entrada_itens') AND name = 'CodigoProduto')
    EXEC sp_rename 'produtos_entrada_itens.CODIGO_PRODUTO', 'CodigoProduto', 'COLUMN';

-- 2. Renomear DESCRICAO -> NomeProduto e ajustar tipo
IF EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('produtos_entrada_itens') AND name = 'DESCRICAO')
   AND NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('produtos_entrada_itens') AND name = 'NomeProduto')
    EXEC sp_rename 'produtos_entrada_itens.DESCRICAO', 'NomeProduto', 'COLUMN';
ALTER TABLE produtos_entrada_itens ALTER COLUMN NomeProduto text NULL;

-- 3. Renomear QUANT -> QuantidadeTributavel e ajustar tipo
IF EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('produtos_entrada_itens') AND name = 'QUANT')
   AND NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('produtos_entrada_itens') AND name = 'QuantidadeTributavel')
    EXEC sp_rename 'produtos_entrada_itens.QUANT', 'QuantidadeTributavel', 'COLUMN';
-- Quantidade corrompida/gigante (float) nao cabe em decimal(15,3) e o ALTER COLUMN falhava com
-- Msg 8115 "estouro aritmetico ao converter float no tipo numeric". So mexe enquanto a coluna ainda
-- for float/real; o que nao cabe (|valor| >= 999999999999) vira 0. Idempotente.
IF EXISTS (SELECT 1 FROM sys.columns c INNER JOIN sys.types ty ON ty.user_type_id = c.user_type_id
           WHERE c.object_id = OBJECT_ID('produtos_entrada_itens') AND c.name = 'QuantidadeTributavel'
             AND ty.name IN ('float', 'real'))
    EXEC('UPDATE produtos_entrada_itens SET QuantidadeTributavel = 0 WHERE QuantidadeTributavel IS NOT NULL AND ABS(CONVERT(float, QuantidadeTributavel)) >= 999999999999');
ALTER TABLE produtos_entrada_itens ALTER COLUMN QuantidadeTributavel decimal(15,3) NULL;

-- 4. EAN: sem renomear, apenas ajustar tipo nvarchar(100) -> varchar(14)
--    Precisa dropar o DEFAULT constraint antes de alterar o tipo
DECLARE @sql NVARCHAR(500)
SELECT @sql = 'ALTER TABLE produtos_entrada_itens DROP CONSTRAINT ' + dc.name
FROM sys.default_constraints dc
INNER JOIN sys.columns c ON dc.parent_object_id = c.object_id AND dc.parent_column_id = c.column_id
WHERE c.object_id = OBJECT_ID('produtos_entrada_itens') AND c.name = 'EAN'

IF @sql IS NOT NULL
    EXEC sp_executesql @sql

-- Normaliza EAN antes de reduzir o tipo: alguns clientes tem lixo/texto/espacos nesse campo
-- (produtos_entrada_itens e staging de importacao), o que fazia o ALTER COLUMN abaixo falhar
-- com "dados seriam truncados" (Msg 8152). Tira espacos das pontas e corta em 14 (GTIN-14 e
-- o maior codigo de barras valido; acima disso e lixo). Idempotente.
UPDATE produtos_entrada_itens
SET EAN = LEFT(LTRIM(RTRIM(EAN)), 14)
WHERE EAN IS NOT NULL AND EAN <> LEFT(LTRIM(RTRIM(EAN)), 14);

ALTER TABLE produtos_entrada_itens ALTER COLUMN EAN varchar(14) NULL;

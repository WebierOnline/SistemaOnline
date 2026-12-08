-- Garantir que o campo não aceita Nulos
ALTER TABLE produtos 
ALTER COLUMN Codigo INT NOT NULL;

-- Codigo duplicado impede a PK (Msg 1505): para com aviso claro em vez de erro generico.
-- Nao renumera sozinho: pedidos/estoque apontam para o codigo. Corrigir os duplicados na mao e rodar de novo.
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('produtos') AND name = 'PK_produtos_Codigo')
   AND EXISTS (SELECT Codigo FROM produtos GROUP BY Codigo HAVING COUNT(*) > 1)
BEGIN
    RAISERROR('Existem codigos de produto duplicados - veja: SELECT Codigo, COUNT(*) FROM produtos GROUP BY Codigo HAVING COUNT(*) > 1. Corrija antes de criar a PK.', 16, 1)
    RETURN
END

-- Criar a Chave Primária
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('produtos') AND name = 'PK_produtos_Codigo')
ALTER TABLE produtos
ADD CONSTRAINT PK_produtos_Codigo PRIMARY KEY (Codigo);

-- Adiciona campo TAGS na tabela produtos
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('produtos') AND name = 'TAGS')
ALTER TABLE [dbo].[produtos]
    ADD [TAGS] NVARCHAR(50) NULL;

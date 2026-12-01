-- TbNFCe_Itens.ValorUnit passa de 2 para 6 casas decimais.
-- Motivo: venda por caixa fechada (PDV). Caixa de 12 a 49,00 tem unitario 4,083333...; com 2 casas (4,08) a NFCe
-- sairia com 12 x 4,08 = 48,96 e nao fecharia com o total da venda (49,00). O XML aceita vUnCom com ate 10 casas.
-- A procedure NFCeIncluir (script 204) grava o unitario exato nas linhas de caixa.
-- Idempotente: so altera se a coluna ainda tem menos de 6 casas. Preserva NULL/NOT NULL.
IF EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('dbo.TbNFCe_Itens') AND name = 'ValorUnit' AND scale < 6)
BEGIN
    DECLARE @sql NVARCHAR(MAX), @nulo NVARCHAR(10);
    SET @sql = N'';

    -- estatistica auto-criada (_WA_Sys_...) sobre a coluna bloqueia o ALTER COLUMN (Msg 5074/4922); estatistica de indice nao se remove aqui
    SELECT @sql = @sql + N'DROP STATISTICS dbo.TbNFCe_Itens.' + QUOTENAME(s.name) + N'; '
      FROM sys.stats s
      JOIN sys.stats_columns sc ON sc.object_id = s.object_id AND sc.stats_id = s.stats_id
      JOIN sys.columns c ON c.object_id = sc.object_id AND c.column_id = sc.column_id
     WHERE s.object_id = OBJECT_ID('dbo.TbNFCe_Itens') AND c.name = 'ValorUnit'
       AND s.name NOT IN (SELECT i.name FROM sys.indexes i WHERE i.object_id = s.object_id AND i.name IS NOT NULL);
    IF LEN(@sql) > 0 EXEC (@sql);

    SELECT @nulo = CASE WHEN is_nullable = 1 THEN N'NULL' ELSE N'NOT NULL' END
      FROM sys.columns WHERE object_id = OBJECT_ID('dbo.TbNFCe_Itens') AND name = 'ValorUnit';
    SET @sql = N'ALTER TABLE dbo.TbNFCe_Itens ALTER COLUMN ValorUnit decimal(16,6) ' + @nulo + N';';
    EXEC (@sql);
END
GO

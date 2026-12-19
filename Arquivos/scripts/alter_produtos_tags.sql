-- Garantir que o campo nao aceita Nulos (a PK exige NOT NULL - Msg 8111)
IF EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('produtos') AND name = 'Codigo' AND is_nullable = 1)
BEGIN
    -- Estatistica (ex.: _WA_Sys_...) sobre Codigo impede o ALTER COLUMN (Msg 5074/4922): remove as que nao pertencem a indice.
    -- Sem filtrar por auto_created (a flag nao e confiavel). O SQL recria depois se precisar.
    DECLARE @stNome sysname, @stSql nvarchar(400)
    DECLARE curSt CURSOR LOCAL STATIC FOR
        SELECT s.name FROM sys.stats s
        INNER JOIN sys.stats_columns sc ON sc.object_id = s.object_id AND sc.stats_id = s.stats_id
        INNER JOIN sys.columns c ON c.object_id = sc.object_id AND c.column_id = sc.column_id
        WHERE s.object_id = OBJECT_ID('produtos') AND c.name = 'Codigo'
          AND NOT EXISTS (SELECT 1 FROM sys.indexes i WHERE i.object_id = s.object_id AND i.name = s.name)
    OPEN curSt
    FETCH NEXT FROM curSt INTO @stNome
    WHILE @@FETCH_STATUS = 0
    BEGIN
        SET @stSql = N'DROP STATISTICS produtos.' + QUOTENAME(@stNome)
        EXEC (@stSql)
        PRINT 'Estatistica removida de produtos.Codigo: ' + @stNome
        FETCH NEXT FROM curSt INTO @stNome
    END
    CLOSE curSt
    DEALLOCATE curSt

    BEGIN TRY
        EXEC ('ALTER TABLE produtos ALTER COLUMN Codigo INT NOT NULL')
    END TRY
    BEGIN CATCH
        DECLARE @msgNN nvarchar(2000), @idxNomes nvarchar(1000)
        SET @idxNomes = ''
        SELECT @idxNomes = @idxNomes + i.name + ' ' FROM sys.indexes i
        INNER JOIN sys.index_columns ic ON ic.object_id = i.object_id AND ic.index_id = i.index_id
        INNER JOIN sys.columns c ON c.object_id = ic.object_id AND c.column_id = ic.column_id
        WHERE i.object_id = OBJECT_ID('produtos') AND c.name = 'Codigo' AND i.name IS NOT NULL
        SET @msgNN = 'Nao foi possivel tornar produtos.Codigo NOT NULL: ' + ERROR_MESSAGE() + ' Indices sobre Codigo: [' + @idxNomes + '] - se houver indice, ele precisa ser recriado depois de tornar a coluna NOT NULL.'
        RAISERROR(@msgNN, 16, 1)
        RETURN
    END CATCH
    IF EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('produtos') AND name = 'Codigo' AND is_nullable = 1)
    BEGIN
        RAISERROR('produtos.Codigo continua aceitando NULL apos o ALTER COLUMN - veja SELECT DB_NAME(), is_nullable FROM sys.columns WHERE object_id = OBJECT_ID(''produtos'') AND name = ''Codigo''.', 16, 1)
        RETURN
    END
END

-- Duplicados IDENTICOS (mesma linha repetida em todas as colunas): apaga as copias extras e fica com uma.
-- Duplicado com dados diferentes NAO e mexido: o aviso abaixo para o script (decisao manual).
-- SET ROWCOUNT e SELECT DISTINCT dinamico: funcionam tambem com banco em compatibilidade 80.
IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('produtos') AND name = 'PK_produtos_Codigo')
   AND EXISTS (SELECT Codigo FROM produtos GROUP BY Codigo HAVING COUNT(*) > 1)
BEGIN
    DECLARE @colsDup nvarchar(3000), @colDup sysname
    SET @colsDup = ''
    DECLARE curCol CURSOR LOCAL STATIC FOR
        SELECT c.name FROM sys.columns c INNER JOIN sys.types t ON t.user_type_id = c.user_type_id
        WHERE c.object_id = OBJECT_ID('produtos')
          AND t.name NOT IN ('text','ntext','image','xml','timestamp','sql_variant','geography','geometry','hierarchyid')
        ORDER BY c.column_id
    OPEN curCol
    FETCH NEXT FROM curCol INTO @colDup
    WHILE @@FETCH_STATUS = 0
    BEGIN
        SET @colsDup = @colsDup + CASE WHEN @colsDup = '' THEN '' ELSE ',' END + QUOTENAME(@colDup)
        FETCH NEXT FROM curCol INTO @colDup
    END
    CLOSE curCol
    DEALLOCATE curCol

    DECLARE @codDup int, @qtdDup int, @distDup int, @extraDup int, @sqlDup nvarchar(3500)
    DECLARE curDup CURSOR LOCAL STATIC FOR
        SELECT Codigo, COUNT(*) FROM produtos GROUP BY Codigo HAVING COUNT(*) > 1
    OPEN curDup
    FETCH NEXT FROM curDup INTO @codDup, @qtdDup
    WHILE @@FETCH_STATUS = 0
    BEGIN
        SET @sqlDup = N'SELECT @n = COUNT(*) FROM (SELECT DISTINCT ' + @colsDup + N' FROM produtos WHERE Codigo = ' + CAST(@codDup AS nvarchar(20)) + N') d'
        EXEC sp_executesql @sqlDup, N'@n int OUTPUT', @n = @distDup OUTPUT
        IF @distDup = 1
        BEGIN
            SET @extraDup = @qtdDup - 1
            SET ROWCOUNT @extraDup
            DELETE FROM produtos WHERE Codigo = @codDup
            SET ROWCOUNT 0
            PRINT 'Produto ' + CAST(@codDup AS varchar(20)) + ': copia(s) identica(s) removida(s): ' + CAST(@extraDup AS varchar(10))
        END
        ELSE
            PRINT 'Produto ' + CAST(@codDup AS varchar(20)) + ': duplicado com dados diferentes - corrigir manualmente'
        FETCH NEXT FROM curDup INTO @codDup, @qtdDup
    END
    CLOSE curDup
    DEALLOCATE curDup
END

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
-- EXEC: em banco com compatibilidade 80 o ADD PRIMARY KEY e validado na compilacao do lote, antes do ALTER COLUMN NOT NULL acima (Msg 8111)
EXEC ('ALTER TABLE produtos ADD CONSTRAINT PK_produtos_Codigo PRIMARY KEY (Codigo)');

-- Adiciona campo TAGS na tabela produtos
IF NOT EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('produtos') AND name = 'TAGS')
ALTER TABLE [dbo].[produtos]
    ADD [TAGS] NVARCHAR(50) NULL;

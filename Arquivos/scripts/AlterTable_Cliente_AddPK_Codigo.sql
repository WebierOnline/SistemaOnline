-- Adiciona Primary Key em cliente.codigo
-- Motivo: Clientes_Cadastro.frm nao tinha protecao nenhuma no banco contra 2
-- terminais cadastrando clientes ao mesmo tempo com o mesmo codigo (o codigo
-- so era recalculado com lock no VB6 - essa PK e' a segunda camada de defesa).
-- Confirmado em 2026-08 que nao havia nenhum codigo duplicado na tabela.

-- 0) So roda se a tabela ainda nao tiver nenhuma Primary Key
IF NOT EXISTS (
    SELECT 1 FROM sys.indexes WHERE object_id = OBJECT_ID('cliente') AND is_primary_key = 1
)
BEGIN
    -- 0b) Duplicados IDENTICOS (mesma linha repetida em todas as colunas): apaga as copias extras e fica com uma.
    --     Pedidos/parcelas apontam pelo codigo, entao nao perdem vinculo. Duplicado com dados DIFERENTES nao e mexido:
    --     a checagem abaixo para o script (decisao manual). SET ROWCOUNT/DISTINCT dinamico funcionam em compat. 80.
    IF EXISTS (SELECT codigo FROM cliente GROUP BY codigo HAVING COUNT(*) > 1)
    BEGIN
        DECLARE @colsDup nvarchar(3000), @colDup sysname
        SET @colsDup = ''
        DECLARE curCol CURSOR LOCAL STATIC FOR
            SELECT c.name FROM sys.columns c INNER JOIN sys.types t ON t.user_type_id = c.user_type_id
            WHERE c.object_id = OBJECT_ID('cliente')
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
            SELECT codigo, COUNT(*) FROM cliente GROUP BY codigo HAVING COUNT(*) > 1
        OPEN curDup
        FETCH NEXT FROM curDup INTO @codDup, @qtdDup
        WHILE @@FETCH_STATUS = 0
        BEGIN
            SET @sqlDup = N'SELECT @n = COUNT(*) FROM (SELECT DISTINCT ' + @colsDup + N' FROM cliente WHERE codigo = ' + CAST(@codDup AS nvarchar(20)) + N') d'
            EXEC sp_executesql @sqlDup, N'@n int OUTPUT', @n = @distDup OUTPUT
            IF @distDup = 1
            BEGIN
                SET @extraDup = @qtdDup - 1
                SET ROWCOUNT @extraDup
                DELETE FROM cliente WHERE codigo = @codDup
                SET ROWCOUNT 0
                PRINT 'Cliente ' + CAST(@codDup AS varchar(20)) + ': copia(s) identica(s) removida(s): ' + CAST(@extraDup AS varchar(10))
            END
            ELSE
                PRINT 'Cliente ' + CAST(@codDup AS varchar(20)) + ': duplicado com dados diferentes - corrigir manualmente'
            FETCH NEXT FROM curDup INTO @codDup, @qtdDup
        END
        CLOSE curDup
        DEALLOCATE curDup
    END

    -- 1) Checagem de seguranca - so roda o ALTER se realmente nao houver duplicado
    IF EXISTS (
        SELECT codigo FROM cliente GROUP BY codigo HAVING COUNT(*) > 1
    )
    BEGIN
        RAISERROR('Existem codigos duplicados em cliente - resolva antes de criar a PK.', 16, 1)
        RETURN
    END

    -- 1b) PK exige coluna NOT NULL (Msg 8111): se codigo for anulavel, torna NOT NULL (mantem o tipo).
    --     Se houver codigo NULL, nao da pra decidir sozinho o numero do cliente - para e avisa.
    IF EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('cliente') AND name = 'codigo' COLLATE Latin1_General_CI_AI AND is_nullable = 1)
    BEGIN
        IF EXISTS (SELECT 1 FROM cliente WHERE codigo IS NULL)
        BEGIN
            RAISERROR('Existem clientes com codigo NULL - corrija (SELECT * FROM cliente WHERE codigo IS NULL) antes de criar a PK.', 16, 1)
            RETURN
        END
        DECLARE @tipo varchar(20), @sqlNN varchar(300)
        SELECT @tipo = t.name FROM sys.columns c INNER JOIN sys.types t ON t.user_type_id = c.user_type_id
        WHERE c.object_id = OBJECT_ID('cliente') AND c.name = 'codigo' COLLATE Latin1_General_CI_AI
        IF @tipo NOT IN ('int', 'bigint', 'smallint')
        BEGIN
            RAISERROR('cliente.codigo nao e inteiro - ajuste o tipo manualmente antes de criar a PK.', 16, 1)
            RETURN
        END
        SET @sqlNN = 'ALTER TABLE cliente ALTER COLUMN codigo ' + @tipo + ' NOT NULL'
        -- Estatistica (ex.: _WA_Sys_...) sobre codigo impede o ALTER COLUMN (Msg 5074/4922): remove as que nao pertencem a indice.
        -- Sem filtrar por auto_created (a flag nao e confiavel). O SQL recria depois se precisar.
        DECLARE @stNome sysname, @stSql nvarchar(400)
        DECLARE curSt CURSOR LOCAL STATIC FOR
            SELECT s.name FROM sys.stats s
            INNER JOIN sys.stats_columns sc ON sc.object_id = s.object_id AND sc.stats_id = s.stats_id
            INNER JOIN sys.columns c ON c.object_id = sc.object_id AND c.column_id = sc.column_id
            WHERE s.object_id = OBJECT_ID('cliente') AND c.name = 'codigo' COLLATE Latin1_General_CI_AI
              AND NOT EXISTS (SELECT 1 FROM sys.indexes i WHERE i.object_id = s.object_id AND i.name = s.name)
        OPEN curSt
        FETCH NEXT FROM curSt INTO @stNome
        WHILE @@FETCH_STATUS = 0
        BEGIN
            SET @stSql = N'DROP STATISTICS cliente.' + QUOTENAME(@stNome)
            EXEC (@stSql)
            PRINT 'Estatistica removida de cliente.codigo: ' + @stNome
            FETCH NEXT FROM curSt INTO @stNome
        END
        CLOSE curSt
        DEALLOCATE curSt

        BEGIN TRY
            EXEC (@sqlNN)
        END TRY
        BEGIN CATCH
            DECLARE @msgNN nvarchar(2000), @idxNomes nvarchar(1000)
            SET @idxNomes = ''
            SELECT @idxNomes = @idxNomes + i.name + ' ' FROM sys.indexes i
            INNER JOIN sys.index_columns ic ON ic.object_id = i.object_id AND ic.index_id = i.index_id
            INNER JOIN sys.columns c ON c.object_id = ic.object_id AND c.column_id = ic.column_id
            WHERE i.object_id = OBJECT_ID('cliente') AND c.name = 'codigo' COLLATE Latin1_General_CI_AI AND i.name IS NOT NULL
            SET @msgNN = 'Nao foi possivel tornar cliente.codigo NOT NULL: ' + ERROR_MESSAGE() + ' Indices sobre codigo: [' + @idxNomes + '] - se houver indice, ele precisa ser recriado depois de tornar a coluna NOT NULL.'
            RAISERROR(@msgNN, 16, 1)
            RETURN
        END CATCH
        IF EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('cliente') AND name = 'codigo' COLLATE Latin1_General_CI_AI AND is_nullable = 1)
        BEGIN
            RAISERROR('cliente.codigo continua aceitando NULL apos o ALTER COLUMN.', 16, 1)
            RETURN
        END
    END

    -- 2) Cria a Primary Key
    -- EXEC: em banco com compatibilidade 80 o ADD PRIMARY KEY e validado na compilacao do lote, antes do ALTER COLUMN NOT NULL acima (Msg 8111)
    EXEC ('ALTER TABLE cliente ADD CONSTRAINT PK_cliente_Codigo PRIMARY KEY (codigo)');
END

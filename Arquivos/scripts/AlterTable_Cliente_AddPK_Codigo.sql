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
        BEGIN TRY
            EXEC (@sqlNN)
        END TRY
        BEGIN CATCH
            DECLARE @msgNN nvarchar(2000)
            SET @msgNN = 'Nao foi possivel tornar cliente.codigo NOT NULL: ' + ERROR_MESSAGE()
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

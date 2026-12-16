USE [cyber_base]
GO
/****** Object:  StoredProcedure [dbo].[BackupBD]    Script Date: 20/02/2026 09:29:56 ******/
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

-- Cliente que nunca teve a procedure: o ALTER falhava com Msg 208 "Nome de objeto dbo.BackupBD invalido".
-- Cria uma casca vazia so se faltar; o ALTER logo abaixo coloca o corpo certo. Idempotente.
IF OBJECT_ID('dbo.BackupBD', 'P') IS NULL
    EXEC('CREATE PROCEDURE [dbo].[BackupBD] @caminhoBK VARCHAR(MAX) AS RETURN');
GO

ALTER PROCEDURE [dbo].[BackupBD](@caminhoBK VARCHAR(MAX)) AS
DECLARE @msg VARCHAR(200)
DECLARE @nm_pasta VARCHAR(100) 
DECLARE @nm_arquivo VARCHAR(1000)
DECLARE @empresa VARCHAR(MAX)

--Desabilita a contagem recuperacao/alteracao de dados
SET NOCOUNT ON

--Valor padrão
SET @msg = ''

--Opa, tem mensagem, entao retorna em formato de erro  
IF (@msg <> '')
 BEGIN
	RAISERROR(@msg, 16, 1)
	RETURN
 END

SELECT @empresa = CNPJ FROM empresa

set @nm_pasta = @caminhoBK + '\' 

/*
set @nm_arquivo = 
    replace(convert(varchar, getdate(), 102), '.', '-') + '__' + 
    replace(@@servername, '\', '-') + '__' + 
    replace(db_name(), '\', '-')
*/

/* DESABILITEI EM 20/02/26 para o arquivo ter somente o nome da empresa sem a data na frente
set @nm_arquivo = 
    replace(convert(varchar, getdate(), 102), '.', '-') + '__' + 
    @empresa
*/

set @nm_arquivo = REPLACE(REPLACE(REPLACE(REPLACE(@empresa, '.', ''), '-', ''), '/', ''), ' ', '')
        
set @nm_arquivo = @nm_pasta + @nm_arquivo + '.bak'


backup database cyber_base to disk = @nm_arquivo with init, copy_only, NO_COMPRESSION

/*
execute sp_msforeachdb '
    use cyber_base
    if db_name() not in (''tempdb'', ''model'', ''msdb'', ''master'')
        begin             
            -- Nome do arquivo: c:\tmp\aaaa-mm-dd__NomeInstancia__NomeBanco.bak
            

            print ''Iniciando o backup: '' + @nm_arquivo
            backup database cyber_base to disk = @nm_arquivo with init, copy_only, NO_COMPRESSION
        end
    else
        print ''Backup do banco cyber_base ignorado.''
     
    '
    
*/    

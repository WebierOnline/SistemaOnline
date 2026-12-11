-- OS - Atendimento Externo (visita no local): a VISITA e independente da OS (agenda de visitas).
-- Quando o tecnico passa o feedback, a visita e convertida em 1 ou mais OS (uma por equipamento):
-- o vinculo fica em OS_Atendimento_Externo_OS. A tabela OS nao e alterada.
-- Tambem cria o servico "TAXA DE VISITA TECNICA" e o parametro COD_SERVICO_TAXA_VISITA. Idempotente.
IF OBJECT_ID('OS_Atendimento_Externo', 'U') IS NULL
BEGIN
    CREATE TABLE OS_Atendimento_Externo (
        CODIGO            INT           NOT NULL PRIMARY KEY,
        COD_CLIENTE       INT           NULL,
        LOCAL_DESCRICAO   VARCHAR(40)   NULL,
        ENDERECO          VARCHAR(100)  NULL,
        NUMERO            VARCHAR(10)   NULL,
        COMPLEMENTO       VARCHAR(60)   NULL,
        BAIRRO            VARCHAR(60)   NULL,
        CIDADE            VARCHAR(60)   NULL,
        UF                VARCHAR(2)    NULL,
        CEP               VARCHAR(10)   NULL,
        REFERENCIA        VARCHAR(100)  NULL,
        TELEFONE_CONTATO  VARCHAR(20)   NULL,
        DATA_AGENDADA     DATETIME      NULL,
        HORA_AGENDADA     VARCHAR(5)    NULL,
        COD_TECNICO       INT           NULL,
        PROBLEMA_RELATADO VARCHAR(500)  NULL,
        STATUS_VISITA     VARCHAR(20)   NOT NULL DEFAULT 'AGENDADA',
        AVISO_TECNICO     BIT           NOT NULL DEFAULT 1,
        AVISO_ENVIADO     DATETIME      NULL
    );
END
GO

-- Tabela que ja existia na 1a versao (visita presa a uma OS): acrescenta colunas novas.
IF OBJECT_ID('OS_Atendimento_Externo', 'U') IS NOT NULL
BEGIN
    IF COL_LENGTH('OS_Atendimento_Externo', 'COD_CLIENTE') IS NULL
        ALTER TABLE OS_Atendimento_Externo ADD COD_CLIENTE INT NULL;
    IF COL_LENGTH('OS_Atendimento_Externo', 'AVISO_TECNICO') IS NULL
        ALTER TABLE OS_Atendimento_Externo ADD AVISO_TECNICO BIT NOT NULL DEFAULT 1;
    IF COL_LENGTH('OS_Atendimento_Externo', 'AVISO_ENVIADO') IS NULL
        ALTER TABLE OS_Atendimento_Externo ADD AVISO_ENVIADO DATETIME NULL;
END
GO

-- Vinculo visita -> OS (uma visita pode gerar varias OS; cada OS pertence a uma visita).
IF OBJECT_ID('OS_Atendimento_Externo_OS', 'U') IS NULL
BEGIN
    CREATE TABLE OS_Atendimento_Externo_OS (
        COD_VISITA INT NOT NULL,
        COD_OS     INT NOT NULL,
        CONSTRAINT PK_OS_Atendimento_Externo_OS PRIMARY KEY (COD_VISITA, COD_OS)
    );
    CREATE UNIQUE INDEX UX_OS_Atendimento_Externo_OS_COD_OS ON OS_Atendimento_Externo_OS (COD_OS);
END
GO

-- 1a versao tinha COD_OS na propria visita: migra para o vinculo e libera a coluna.
IF COL_LENGTH('OS_Atendimento_Externo', 'COD_OS') IS NOT NULL
BEGIN
    IF EXISTS (SELECT 1 FROM sys.indexes WHERE name = 'UX_OS_Atendimento_Externo_COD_OS'
               AND object_id = OBJECT_ID('OS_Atendimento_Externo'))
        DROP INDEX UX_OS_Atendimento_Externo_COD_OS ON OS_Atendimento_Externo;
    EXEC('INSERT INTO OS_Atendimento_Externo_OS (COD_VISITA, COD_OS)
          SELECT A.CODIGO, A.COD_OS FROM OS_Atendimento_Externo A
          WHERE A.COD_OS IS NOT NULL
            AND NOT EXISTS (SELECT 1 FROM OS_Atendimento_Externo_OS V WHERE V.COD_OS = A.COD_OS)');
    IF EXISTS (SELECT 1 FROM sys.columns WHERE object_id = OBJECT_ID('OS_Atendimento_Externo')
               AND name = 'COD_OS' AND is_nullable = 0)
        ALTER TABLE OS_Atendimento_Externo ALTER COLUMN COD_OS INT NULL;
END
GO

-- Servico da taxa de visita: so cria se ainda nao existir (nao mexe em codigos existentes).
-- So no OS_Servicos de cadastro (CODIGO/SERVICO/VALOR). Nas OS Automoveis/Motores/Informatica a OS_Servicos
-- e a tabela de ITENS da OS (cod_os/descricao/preco...), sem SERVICO/VALOR: pula. EXEC porque o SQL Server
-- valida as colunas do lote inteiro antes de rodar (o IF sozinho nao evita "Nome de coluna invalido").
IF OBJECT_ID('OS_Servicos', 'U') IS NOT NULL
   AND COL_LENGTH('OS_Servicos', 'SERVICO') IS NOT NULL
   AND COL_LENGTH('OS_Servicos', 'VALOR') IS NOT NULL
    EXEC('IF NOT EXISTS (SELECT 1 FROM OS_Servicos WHERE SERVICO = ''TAXA DE VISITA TECNICA'')
              INSERT INTO OS_Servicos (CODIGO, SERVICO, VALOR)
              SELECT ISNULL(MAX(CODIGO), 0) + 1, ''TAXA DE VISITA TECNICA'', 0 FROM OS_Servicos;');
GO

-- Parametro: codigo do servico usado como taxa (o cliente pode trocar por outro servico).
IF OBJECT_ID('OS_Servicos', 'U') IS NOT NULL
   AND COL_LENGTH('OS_Servicos', 'SERVICO') IS NOT NULL
   AND NOT EXISTS (SELECT 1 FROM configuracao WHERE config_nome = 'COD_SERVICO_TAXA_VISITA')
    EXEC('INSERT INTO configuracao (config_nome, config_valor)
          SELECT ''COD_SERVICO_TAXA_VISITA'', CONVERT(varchar(20), MIN(CODIGO))
          FROM OS_Servicos WHERE SERVICO = ''TAXA DE VISITA TECNICA''
          HAVING MIN(CODIGO) IS NOT NULL;');
GO

-- Configuracao_Geral.frm: novo combo cboTipoVendas (VAREJO / ATACAREJO / ATACADO).
-- A tabela configuracao e generica (config_nome/config_valor): so falta a LINHA default.
IF NOT EXISTS (SELECT 1 FROM configuracao WHERE config_nome = 'TIPO_VENDA')
    INSERT INTO configuracao (config_nome, config_valor) VALUES ('TIPO_VENDA', 'VAREJO');
GO

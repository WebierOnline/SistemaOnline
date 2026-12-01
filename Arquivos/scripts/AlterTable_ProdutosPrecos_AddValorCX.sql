-- Valor da caixa fechada (venda por EAN da caixa no PDV). Fica em Produtos_Precos, como os outros valores.
-- Default 0 = produto sem preco de caixa (PDV usa o atacado a vista).
IF COL_LENGTH('Produtos_Precos', 'VALOR_CX') IS NULL
    ALTER TABLE Produtos_Precos ADD VALOR_CX decimal(18,3) NOT NULL CONSTRAINT DF_Produtos_Precos_VALOR_CX DEFAULT 0;
GO

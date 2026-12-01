-- pedidos_itens.VendaCaixa: marca a linha do pedido vendida pela CAIXA FECHADA (leitura do Produtos.EANCaixa no PDV).
-- Venda por caixa entra com a quantidade da caixa (Produtos.Fracionamento) e preco de atacado; fica em linha propria,
-- separada da linha de unidade do mesmo produto (precos diferentes).
-- NULL ou 0 = venda por unidade (todas as vendas antigas). Coluna anulavel de proposito: nao reescreve a tabela.
-- O PDV so trata a caixa depois que esta coluna existe (ate la comporta-se como antes).

IF COL_LENGTH('pedidos_itens', 'VendaCaixa') IS NULL
    ALTER TABLE pedidos_itens ADD VendaCaixa bit NULL;
GO

-- Etiquetas de gondola (Online Commerce > Impressoes > Etiquetas de Gondola): preco que saiu na etiqueta.
-- Cada impressao grava o preco de venda de cada produto impresso. Produto que ja teve etiqueta e cujo preco
-- de venda atual ficou diferente aparece no aviso "preco diferente da etiqueta de gondola" e no botao
-- "Preco Mudou"; ao imprimir de novo, o preco gravado passa a ser o novo e o produto sai da lista.
-- O sistema tambem cria a tabela sozinho na primeira impressao, se este script nao tiver rodado.
IF OBJECT_ID('dbo.Etiquetas_Gondola_Precos', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.Etiquetas_Gondola_Precos (
        cod_produto  INT           NOT NULL CONSTRAINT PK_Etiquetas_Gondola_Precos PRIMARY KEY,
        preco        DECIMAL(16,2) NOT NULL,
        impresso_em  DATETIME      NOT NULL CONSTRAINT DF_Etiquetas_Gondola_Precos_em DEFAULT GETDATE()
    );
END
GO

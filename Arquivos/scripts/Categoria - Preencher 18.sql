-- Categorias padrao do tipo de empresa 18 (Maquiagem, Cosmeticos e Perfumaria).
-- Idempotente: so insere a categoria que ainda nao existe para o tipo.
INSERT INTO Categorias (Categoria, Tipo_Empresa)
SELECT s.Categoria, s.Tipo_Empresa
FROM (VALUES
  ('MAQUIAGEM - ROSTO (BASE, CORRETIVO, PÓ)', 18),
  ('MAQUIAGEM - OLHOS (SOMBRA, DELINEADOR, MÁSCARA)', 18),
  ('MAQUIAGEM - SOBRANCELHAS', 18),
  ('MAQUIAGEM - LÁBIOS (BATOM, GLOSS)', 18),
  ('BLUSH, ILUMINADOR E BRONZEADOR', 18),
  ('PERFUMES FEMININOS', 18),
  ('PERFUMES MASCULINOS', 18),
  ('PERFUMES INFANTIS E UNISSEX', 18),
  ('DESODORANTES COLONIA E BODY SPLASH', 18),
  ('CUIDADOS COM A PELE (HIDRATANTES, SÉRUNS)', 18),
  ('PROTETOR SOLAR E PÓS-SOL', 18),
  ('LIMPEZA FACIAL', 18),
  ('SHAMPOOS E CONDICIONADORES', 18),
  ('TRATAMENTO CAPILAR (MÁSCARAS, ÓLEOS)', 18),
  ('COLORAÇÃO E TINTURAS', 18),
  ('ESMALTES E CUIDADOS COM AS UNHAS', 18),
  ('SABONETES E BANHO', 18),
  ('DESODORANTES E ANTITRANSPIRANTES', 18),
  ('BARBA E PÓS-BARBA', 18),
  ('DEPILAÇÃO', 18),
  ('KITS E PRESENTES', 18),
  ('PINCÉIS, ESPONJAS E ACESSÓRIOS', 18),
  ('CUIDADOS ORAIS', 18),
  ('MINIATURAS E AMOSTRAS', 18),
  ('OUTROS', 18)
) AS s (Categoria, Tipo_Empresa)
WHERE NOT EXISTS (
    SELECT 1 FROM Categorias c
    WHERE c.Categoria = s.Categoria AND c.Tipo_Empresa = s.Tipo_Empresa
);
GO

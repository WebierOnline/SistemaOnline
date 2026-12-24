-- Categorias padrao do tipo de empresa 19 (Loja de Moveis e Eletros).
-- Idempotente: so insere a categoria que ainda nao existe para o tipo.
INSERT INTO Categorias (Categoria, Tipo_Empresa)
SELECT s.Categoria, s.Tipo_Empresa
FROM (VALUES
  ('SOFÁS E ESTOFADOS', 19),
  ('RACKS, PAINÉIS E ESTANTES', 19),
  ('MESAS E CADEIRAS', 19),
  ('GUARDA-ROUPAS E ROUPEIROS', 19),
  ('CAMAS, BOX E BERÇOS', 19),
  ('COLCHÕES', 19),
  ('COZINHAS E ARMÁRIOS', 19),
  ('CÔMODAS E CRIADOS-MUDOS', 19),
  ('MÓVEIS DE ESCRITÓRIO', 19),
  ('MÓVEIS PARA ÁREA EXTERNA', 19),
  ('GELADEIRAS E FREEZERS', 19),
  ('FOGÕES E COOKTOPS', 19),
  ('MÁQUINAS DE LAVAR E SECAR', 19),
  ('TELEVISORES E ÁUDIO', 19),
  ('AR-CONDICIONADO E VENTILADORES', 19),
  ('MICRO-ONDAS E FORNOS ELÉTRICOS', 19),
  ('ELETROPORTÁTEIS', 19),
  ('CAMA, MESA E BANHO', 19),
  ('UTILIDADES DOMÉSTICAS', 19),
  ('DECORAÇÃO, TAPETES E CORTINAS', 19),
  ('ILUMINAÇÃO', 19),
  ('OUTROS', 19)
) AS s (Categoria, Tipo_Empresa)
WHERE NOT EXISTS (
    SELECT 1 FROM Categorias c
    WHERE c.Categoria = s.Categoria AND c.Tipo_Empresa = s.Tipo_Empresa
);
GO

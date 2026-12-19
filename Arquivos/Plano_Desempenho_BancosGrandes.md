# Plano: desempenho com bancos de dados grandes

**Status:** planejado, NÃO iniciado. Começar **depois de terminar de atualizar todos os clientes** (decisão do usuário em 2026-12-19).

## Contexto
- SQL Server Express (2014 SP3 nos clientes recentes; alguns 2008 R2), limite de **1 GB de RAM** para o motor e 10 GB por banco (4 GB no 2008 R2).
- Cliente de referência (2026-12-19): `cyber_base` com 1,6 GB e ~223 mil NFC-e desde 2021 (50-54 mil/ano em 2025/2026). Maiores tabelas: `TbNFCe_Itens` 592 MB, `TbNFCe` 336 MB, `PEDIDOS_ITENS` 214 MB, `PEDIDOS` 199 MB, `PARCELAS` 111 MB. Sem lixo nem duplicação (2 itens órfãos). Crescimento estimado 300-400 MB/ano: longe do limite de 10 GB, o problema é lentidão, não espaço.
- Atenção ao medir tamanho: ao somar `sys.partitions` com `sys.allocation_units` as linhas saem em dobro em tabelas com LOB (usar só `index_id IN (0,1)` e `data_compression`/`MAX(p.rows)` por partição). Os MB estão certos.
- Alguns clientes têm banco em **compatibilidade 80** (ver [[feedback_compat80_add_pk_exec]]).

## Ordem de execução (custo-benefício)
1. **Medir antes de mexer.** `Database.cls` registra em log as consultas acima de ~2 s (SQL, tela, duração). Em algumas semanas, lista real das 10 piores nos clientes grandes. Alternativa sem código: `sys.dm_exec_query_stats`.
2. **Manutenção automática** (tarefa agendada do Windows, o Express não tem SQL Agent), semanal: `sp_updatestats`, reorganizar/reconstruir índices fragmentados, `DBCC CHECKDB` (teria pego a corrupção do cliente de 2026-12). Junto: `AUTO_CLOSE` OFF, `AUTO_SHRINK` OFF, compatibilidade 80 -> 100 ou mais (testar em cópia antes), crescimento do arquivo fixo em MB.
3. **Índices certos** nas tabelas grandes (`PEDIDOS`, `PEDIDOS_ITENS`, `PARCELAS`, `TbNFCe`, `TbNFCe_Itens`), guiados pelo item 1 e por `sys.dm_db_missing_index_details`. Por script no manifesto, idempotente. Custo: INSERT mais lento e espaço.
4. **Consultas sargable e filtradas**: sempre filtrar por período (cuidado com a opção "Todas"), sem `YEAR(data) = x` no WHERE (usar `>= e <`), sem `SELECT *`, limitar/paginar o que vai para o grid.
5. **Tabelas de resumo** (totais por dia/mês) alimentadas no fechamento de caixa ou por tarefa, para dashboards e relatórios gerenciais não varrerem milhões de linhas.
6. **Arquivar histórico** (vendas com mais de 3-5 anos) em banco/tabelas de histórico. Mais delicado: pedido, parcelas, NFC-e e itens são ligados e relatórios multi-ano precisam ler os dois lados. Particionamento não existe no Express. Só se o item 1 mostrar necessidade.
7. **Hardware/versão**: SSD é o que mais ajuda (RAM do Express é o gargalo). Express 2019/2022 sobe para ~1,4 GB e melhora o otimizador. Edição paga só se algum cliente chegar perto de 10 GB.
8. **Longo prazo**: na migração C#/.NET ([[project_mesascomandas_migracao_csharp]]), camada de serviço com consultas paginadas e filtradas por padrão.

## Recomendação
Começar por 1 (medir) e 2 (manutenção): baratos, seguros, valem para todos os clientes. Os dados do 1 dizem se precisa índice novo (3) ou tabela de resumo (5). Arquivar (6) e trocar de versão/banco (7/8) só com evidência.

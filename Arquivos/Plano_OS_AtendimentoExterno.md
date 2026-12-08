# Plano — OS com Atendimento Externo (visita no local)

Status: **só desenho, nenhum código alterado.** Decisões de 27/11/2026.
Form alvo: `OrdemServico\Forms\OS_Recapadora.frm` (único em uso, multi-ramo).

## Cenário
Ramos como climatização: cliente liga, a equipe agenda data/hora/local, sai pela manhã com a lista de visitas, avalia no local, avisa a loja, a loja orça, o cliente aprova, e a OS segue o fluxo normal. Visita sem serviço pode ser cobrada por uma taxa de visita.

## Decisões
1. **Tabela paralela** `OS_Atendimento_Externo`, uma visita por OS (por enquanto).
2. **Janela aberta por botão** na OS (não aba).
3. **Equipamento opcional** na entrada quando a OS é Externa (marca/modelo preenchidos depois).
4. **Taxa de visita por parâmetro**, não por código fixo.
5. **Um equipamento por OS** (como hoje). Múltiplos fica para o futuro (ver final).

## Tabela `OS_Atendimento_Externo`
| Coluna | Tipo | Obs |
|---|---|---|
| CODIGO | int PK | |
| COD_OS | int | vínculo com OS (único por enquanto) |
| LOCAL_DESCRICAO | varchar(40) | casa, trabalho, loja... |
| ENDERECO, NUMERO, BAIRRO, CIDADE, UF, CEP | varchar | puxados do cliente, editáveis; NÃO alteram o cadastro do cliente |
| REFERENCIA | varchar(100) | ponto de referência |
| DATA_AGENDADA | datetime | gravar com `yyyymmdd` |
| HORA_AGENDADA | varchar(5) | |
| COD_TECNICO | int | funcionário |
| PROBLEMA_RELATADO | varchar(500) | ex.: "ar não esfria" |
| STATUS_VISITA | varchar(20) | AGENDADA / EM DESLOCAMENTO / REALIZADA / CANCELADA |
| TELEFONE_CONTATO | varchar(20) | opcional |

Script idempotente (`IF NOT EXISTS`), numerado no `_manifesto.txt`, espelhado em `C:\scripts`.
A OS é "Externa" quando existe linha na tabela (a tabela `OS` não ganha colunas).

## Taxa de visita
- Script cria o serviço **TAXA DE VISITA TÉCNICA**, valor 0,00, no próximo código livre de `OS_Servicos` (só se não existir). **Não mexe no código 1 nem em OS antigas.**
- Parâmetro na tabela `configuracao` (config_nome/config_valor): `COD_SERVICO_TAXA_VISITA` guarda o código.
- Ao criar atendimento externo: pergunta "Adicionar taxa de visita?". Se sim, lança o serviço na OS (via `OS_Servicos_Auto`, com `cod_servico`). O usuário pode remover manualmente.
- Se o valor da taxa for 0,00: avisar "cadastre o valor da taxa" em vez de lançar item zerado.

## Fases
1. **Fase 1:** tabela + script; botão "Atendimento Externo" na OS; janela com endereço (puxa do cliente, editável), agenda, técnico, problema relatado; equipamento opcional quando externa; status AGENDADA.
2. **Fase 2:** relatório "Roteiro de Visitas / Agenda Externa" (filtro por data e técnico: hora, nº OS, cliente, telefone/WhatsApp, endereço, equipamento, problema, espaço em branco para anotações); taxa de visita (parâmetro + pergunta).
3. **Fase 3:** status AGUARDANDO APROVAÇÃO (reaproveitar `cmdOrcamentoPDF`); botão/aviso WhatsApp ("técnico a caminho", usa `WhatsAppApiKey`).

## Cuidados técnicos
- `.frm` só por Python binário (cp1252, CRLF); nunca Edit tool.
- Datas no SQL sempre `yyyymmdd`; números via `SQLNum`/`Val(Replace(...))`.
- Janela nova: se abrir de form modal, usar `vbModal` (erro 401).
- Só `OS_Servicos_Auto.cod_servico` confirmado como vínculo por código; checar `OS_Servicos_recapadora` se algo tocar nesses códigos.
- Parâmetro novo em `configuracao`: seguir o padrão de `HABILITAR_COMP`.

## FUTURO (não fazer agora): múltiplos equipamentos por OS
Dentro da OS, opção `( ) Único  ( ) Múltiplos`. Em "Múltiplos", cada equipamento tem sua própria entrada (marca/modelo/problema) e seus próprios serviços e produtos, separados por equipamento. Exige tabela de equipamentos da OS e vínculo dos itens (`OS_Servicos_Auto` e `pedidos_itens`) com o equipamento. Hoje fica um equipamento só.

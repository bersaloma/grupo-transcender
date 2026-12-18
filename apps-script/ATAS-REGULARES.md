# Atas regulares

Implementação preparada para Fechada, Temática e Estudo. A ata administrativa mantém o fluxo atual.

## Configuração e implantação

1. Destino confirmado pelo usuário: https://docs.google.com/spreadsheets/d/10KC9BhB0TfDunI08hkHtBZQLdhWH1VGmd41__g7aoMQ/edit#gid=1462863801 — aba Form Responses 1. Metadados e cabeçalhos conferidos.
2. No projeto Apps Script já utilizado pelo quadro, atualizar Codigo.gs e os padrões de ATA_REGULAR_SHEET_ID e ATA_REGULAR_ABA já apontam para o destino confirmado. Se houver propriedades com esses nomes, devem apontar para o mesmo destino.
3. Atualizar a implantação existente de aplicativo da Web com uma nova versão, mantendo a URL atual e as permissões já aprovadas. Um commit no GitHub não atualiza essa implantação.
4. Testar um registro identificado como teste na aba confirmada, conferir os campos e repetir o envio com o mesmo ID para verificar atualização sem duplicação. Não apagar registros reais.
5. Somente então publicar index.html em main.

## Comportamento

- Rascunho salvo neste navegador; não sincroniza entre aparelhos. O navegador precisa permitir armazenamento local.
- Data de abertura preservada após meia-noite. Nova reunião substitui o rascunho somente com confirmação.
- Campos distribuídos no roteiro e revisão final antes de enviar.
- ID por reunião, bloqueio de concorrência no Apps Script, reserva do ID antes de gravar os campos e atualização por ID em novas tentativas.
- Confirmação de sucesso exige resposta do servidor com ID e data do salvamento. Erros preservam o rascunho. Alterações durante o envio continuam pendentes.
- Colunas existentes são preservadas; colunas complementares são acrescentadas quando necessário. Fórmulas em colunas extras não são sobrescritas.

## Validação executada localmente

Chromium em 1440×900 e 390×844: edição/persistência de campos e localidades; recarga; passagem da meia-noite; revisão; validação; confirmação simulada; reenvio idêntico; falha; alterações durante envio; três tipos regulares sem erros de JavaScript.

Backend em ambiente simulado: validação de data/horário/contagens; mapeamento das colunas antigas; atualização da mesma linha e preservação do carimbo original; escape de fórmulas; destino padrão confirmado; repetição após falha parcial.

Implantação Apps Script atualizada para a versão 12 em 18/12/2026. Teste real confirmou inclusão e atualização na mesma linha (A373), com preservação das colunas existentes. O registro temporário de teste foi removido e a linha conferida vazia. O destino é a planilha e aba confirmadas acima.

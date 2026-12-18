# Atas regulares

Implementação preparada para Fechada, Temática e Estudo. A ata administrativa mantém o fluxo atual.

## Configuração pendente antes de ativar em produção

1. Confirmar a planilha que recebe o formulário atual. A planilha Form Atas Nov 2026 (respostas) encontrada tem 9 colunas; o formulário atual tem 14 perguntas. Não foi presumida a ligação entre ambos.
2. No projeto Apps Script já utilizado pelo quadro, atualizar Codigo.gs e definir a propriedade ATA_REGULAR_SHEET_ID com o ID confirmado. Definir ATA_REGULAR_ABA com o nome exato da aba de respostas; o padrão é Respostas ao formulário 1.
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

Backend em ambiente simulado: validação de data/horário/contagens; mapeamento das colunas antigas; atualização da mesma linha e preservação do carimbo original; escape de fórmulas; destino ausente; repetição após falha parcial.

O salvamento real na planilha e a publicação permanecem pendentes da confirmação do destino e da atualização da implantação Apps Script.

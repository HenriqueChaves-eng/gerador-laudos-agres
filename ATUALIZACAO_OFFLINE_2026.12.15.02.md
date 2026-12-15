# Atualizacao da Coleta Offline - Audios em Lote

Versao da coleta: 2026.12.15.02. Android: 1.0.20, versionCode 21.
Mantido o aplicativo anterior, sem intranet. O gerador online nao foi alterado.

## Alteracoes

- Arrastar um ou varios arquivos para a area de audios, inclusive sobre a lista.
- Selecionar varios audios de uma vez pelo botao ja existente.
- Novos lotes sao acrescentados aos audios salvos, sem substituir os anteriores.
- Importacoes de fotos e audios compartilham uma fila para evitar sobreposicao.
- Progresso de importacao, recusa de arquivos que nao sao audios e limite de
  100 MB por audio, sem descartar os outros arquivos do lote.
- Exportar, limpar e sair durante uma importacao usam as mesmas protecoes
  implementadas para as fotos. Os arquivos de audio nao sao recompactados.
- Fotos continuam aceitando selecao e arraste em lote nas evidencias. Cada
  campo do cabecalho continua aceitando uma foto, com confirmacao de troca.
- Mantida a lista com Arnaldo Neto e a preservacao dos tecnicos de coletas antigas.

## Entrega

Publique os arquivos de arquivos_finais_github.zip no mesmo repositorio,
mantendo a estrutura. O endereco do GitHub Pages continua o mesmo. A publicacao
nao e feita automaticamente por esta entrega. Abra a pagina com internet para
receber o novo cache. Nao limpe dados do navegador; exporte suas coletas antes
de atualizar. O banco e o formato do pacote nao foram alterados.

Para Android, gere o APK no GitHub Actions usando o projeto atualizado. O ZIP
contem o codigo e o workflow, nao um APK compilado. A assinatura deve ser a mesma
da instalacao existente; nao desinstale um aplicativo com coletas sem backup.

Esta alteracao permite importar arquivos de audio, mas nao modifica a gravacao
do microfone nem garante que todo formato possa ser reproduzido pelo navegador.
O manual 1.0.18 continua como referencia do fluxo anterior.

## Verificacao

- 50 testes estruturais e de regressao do projeto aprovados.
- 26 testes de fotos aprovados, incluindo lotes, importacoes consecutivas,
  reabertura, imagens invalidas e preservacao das fotos anteriores.
- 23 testes de audio aprovados, incluindo lotes de 50 arquivos, selecao multipla,
  arrastar sobre a lista, preservacao dos bytes e reabertura, importacao sem rede,
  arquivos de tipo incorreto, limite por arquivo e falha de leitura simulada.
- Conferencia visual em 320, 390, 768 e 1440 px, sem extravasar a pagina.

Os testes de interface usam Edge/Chromium com Playwright, arquivos sinteticos
e navegador isolado. Nao houve teste fisico em Android, iPhone ou iPad nem
compilacao do APK nesta etapa. Nenhum audio real de atendimento foi enviado
para servicos externos durante esta verificacao.

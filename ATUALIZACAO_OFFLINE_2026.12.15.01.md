# Atualizacao da Coleta Offline - 15/12/2026

Versao da coleta: 2026.12.15.01. Projeto Android: 1.0.19, versionCode 20.
Esta entrega mantem o aplicativo anterior, sem incluir a intranet.
O codigo do gerador online e o formato dos pacotes nao foram alterados.

## Alteracoes

- Arrastar arquivos de imagem para o respectivo campo no computador.
- Lotes de fotos sao acrescentados as evidencias, sem substituir as anteriores.
- O cabecalho continua aceitando uma foto por campo. A substituicao pede
  confirmacao; um lote nao substitui a foto silenciosamente.
- Arquivos invalidos sao recusados sem remover as fotos ja salvas.
- Importacoes de fotos usam uma fila, inclusive ao combinar arrastar e Galeria.
  Limpar e exportar ficam bloqueados enquanto ha fotos em processamento.
- Camera e Galeria continuam disponiveis no computador e nos dispositivos moveis.
- Arnaldo Neto substitui Caiky Lima na lista para novas selecoes. Coletas antigas
  mantem o nome que ja estava salvo; nao se trata de renomear a mesma pessoa.

## Publicacao

Use arquivos_finais_github.zip no repositorio atual, mantendo a estrutura.
Para iPhone/iPad, publique docs pelo GitHub Pages. Atualize a pagina com internet
para receber o novo cache. Nao limpe os dados do navegador; exporte uma copia de
seguranca das coletas antes de atualizar.

Para Android, o ZIP inclui o projeto e o workflow, nao o APK compilado. Gere o
APK no GitHub Actions. Uma atualizacao sobre o APK instalado requer a mesma
assinatura de compilacao; nao desinstale uma versao com coletas sem backup.

O manual 1.0.18 permanece como referencia do fluxo, que nao mudou. Esta nota
descreve os novos controles. Nenhum dado real de atendimento e incluido no ZIP.

## Verificacao desta entrega

- 50 testes estruturais e de regressao do projeto aprovados.
- 26 testes de interface no Edge/Chromium com Playwright aprovados, incluindo
  lotes de 50 fotos, mistura de Galeria e arrastar, imagens invalidas, confirmacao
  de substituicao, nome do tecnico, nome do pacote e reabertura da coleta.
- Conferencia visual em 320, 390, 768 e 1440 px, sem extravasar a pagina.
- Testes executados com dados sinteticos em navegador isolado.

Nao houve compilacao do APK nem teste fisico em Android, iPhone ou iPad nesta
etapa. As verificacoes de navegador nao substituem a validacao nesses aparelhos.

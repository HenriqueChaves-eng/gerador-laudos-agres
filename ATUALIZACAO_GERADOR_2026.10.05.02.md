# Atualizacao do Gerador Online

Data: 05/10/2026
Versao: 2026.10.05.02

## Publicacao

Extraia `atualizacao_gerador_online_2026.10.05.02.zip` e substitua `app.py` e
`requirements.txt` na raiz do repositorio no GitHub. Aguarde a atualizacao
do Streamlit e confira `Gerador 2026.10.05.02` no rodape. O modelo Word e
as dependencias existentes continuam sendo utilizados.

Atualiza somente o gerador online. Nao exige novo APK nem atualizacao da
PWA do iPhone/iPad. Reimporte o mesmo pacote offline; nao precisa refazer
o atendimento ou tirar as fotos novamente.

## Correcoes

- Mantidos o esquema JSON, os idiomas portugues do Brasil/espanhol/ingles
  e a recuperacao de respostas invalidas ou interrompidas da revisao anterior.
- Temperatura deterministica na geracao para reduzir variacoes desnecessarias.
- Leitura tecnica das fotos separada da redacao do relato, uma foto por vez,
  com recortes temporarios para facilitar a leitura de etiquetas pequenas.
  Os recortes nao substituem as fotos originais do Word/ZIP.
- Instrucoes para nao misturar identificadores de tela, ECU e ANP; dados
  ilegíveis nao devem ser completados por aproximacao ou leitura de barras.
- Rejeicao de linhas com valores degenerados ou repeticoes excessivas no OCR.
- Uma foto cuja leitura nao se conclua apos duas tentativas e sinalizada como
  nao confirmada. Ela continua no Word e ZIP, sem bloquear a interpretacao
  das anotacoes/audios e das demais imagens.
- Corrigido o reconhecimento de local como
  `Metalfor - Marcos Juarez, Cordoba - Argentina` no nome do arquivo.
- Data final do atendimento e tecnico selecionado no offline continuam
  prevalecendo sobre os valores sugeridos pela IA.

## Limites

A leitura individual acrescenta chamadas a IA por foto prioritaria e pode
aumentar tempo de processamento e consumo de cota. Sao ate duas tentativas
por foto e ate quatro para a interpretacao estruturada/recuperacao do relato.
Erros definitivos de servico continuam preservando o pacote para nova tentativa.

Reconhecimento visual nao e garantia de exatidao absoluta. Etiquetas pequenas,
desfocadas ou cortadas podem nao permitir confirmar um identificador. Nunca
trate a aprovacao de testes como garantia de ausencia de bugs ou erros de OCR.

## Testes

- 47 testes automatizados do gerador aprovados, incluindo leitura isolada,
  preservacao de arquivos, recuperacao, idiomas e estrutura Word/ZIP.
- 50 verificacoes da bateria existente aprovadas, totalizando 97 testes.
- Validacao do pacote real de Mauro: ZIP/JSON integros; 16 fotos e uma
  assinatura importadas sem perdas; original preservado.
- Na reproducao inicial, a primeira resposta da IA terminou com MAX_TOKENS;
  a retentativa recuperou a geracao. Isso confirma uma falha de resposta da
  IA naquele teste, nao corrupcao do pacote offline.
- Geracao externa final concluida em portugues, com datas e tecnico do pacote,
  relato com 347 palavras e ZIP com as 16 fotos mais a assinatura. A leitura
  nao confirmou a etiqueta da ECU; as tentativas de OCR nao bloquearam o relato.
- Identificadores principais da tela e ANP40 conferidos com as fotos. Valores
  nao confirmados, como o numero de serie da ECU, nao foram completados.
- A verificacao visual de paginacao no Word permanece pendente: o renderizador
  desta maquina nao encontra LibreOffice. Nao houve alteracao de layout nesta
  revisao; os testes de documento foram estruturais.

## Repetir

Com as dependencias do projeto instaladas:

```text
python tools/audit_project_50_tests.py
python tools/test_online_multilingual.py
python tools/validate_offline_package.py "caminho/do/pacote.zip"
```

A opcao `--live` no ultimo comando envia fotos/anotacoes ao Gemini configurado,
consome sua cota e gera um Word/ZIP de teste. Use apenas com autorizacao para
os dados envolvidos. Os arquivos reais ficam na pasta local de testes,
excluida dos pacotes de entrega; credenciais nao sao incluidas.

# Auditoria Final de Campo - Agres

## Revisao de Localizacao e Identificacao em 20/10/2026

Gerador: `2026.10.20.01`. APK e PWA permanecem inalterados.

- Identificacao municipal de coordenadas brasileiras por malhas oficiais do
  IBGE e geometria Shapely. As coordenadas sao processadas localmente, com
  cache das malhas, timeout e fallback sem bloquear a geracao.
- Conferencia separada dos identificadores da tela antes da redacao, preservando
  valores que coincidam em leituras diferentes. Correcao de O/zero limitada a
  codigos de modelo conhecidos, sem reescrever numeros de serie ou versoes.
- Pacote real importado com seis audios e 45 fotos; geracao externa concluida
  com versao da tela confirmada e municipio/UF no relatorio e nome do arquivo.
- Copia corrigida do documento enviado preserva relato e 45 fotos originais,
  com somente dois paragrafos alterados. Documento conferido no Microsoft Word
  e nas imagens das 27 paginas, sem alterar a diagramacao original.
- 120 testes automatizados aprovados: 50 da auditoria, 47 do gerador
  multilingue e 23 de localizacao e identificadores. Isso nao constitui garantia
  de ausencia de bugs ou de exatidao integral da transcricao tecnica.
- Detalhes e limitacoes em `ATUALIZACAO_GERADOR_2026.10.20.01.md`.

## Validacao do Pacote Real em 05/10/2026

Gerador atual: `2026.10.05.02`. Coleta offline e APK permanecem inalterados.

- Pacote real importado sem erros: 16 fotos, uma assinatura, nenhum audio.
  ZIP/JSON integro e hash do arquivo original preservado.
- Reproduzida resposta inicial do Gemini interrompida por `MAX_TOKENS`.
  A retentativa recuperou a geracao; nao foi identificada corrupcao da coleta.
- Adicionada leitura individual das fotos com recortes temporarios para OCR,
  evitando o compartilhamento de contexto entre etiquetas de componentes.
- Leituras interrompidas/nao confirmadas de uma foto nao bloqueiam o relato.
  Identificadores degenerados sao descartados e as fotos continuam no Word/ZIP.
- Teste externo final com sete fotos prioritarias: nove chamadas, incluindo
  duas tentativas interrompidas na etiqueta da ECU; geracao final concluida.
- Conferidos identificadores principais da tela e ANP40 com as fotos. O numero
  de serie da ECU nao foi confirmado e nao foi preenchido por aproximacao.
- Word e ZIP estruturalmente integros, com todas as fotos e assinatura;
  relato com 347 palavras, tecnico/datas corretos e pendencia da licenca mantida.
- Corrigido o nome da localizacao internacional com cidade/provincia e tracos.
- 47 testes especificos do gerador aprovados. Somados aos 50 da bateria
  existente, a verificacao automatizada contempla 97 testes.
- OCR continua sujeito a erros; estes testes nao garantem ausencia de bugs nem
  dispensam conferencias de dados criticos. Paginação visual nao verificada,
  pois o renderizador local nao encontra LibreOffice.
- Instrucoes de publicacao em `ATUALIZACAO_GERADOR_2026.10.05.02.md`.

## Revalidacao do Gerador Online em 05/10/2026

Gerador: `2026.10.05.01`. Os dados abaixo registram a revisao anterior da coleta
offline; as versoes da PWA e do APK continuam as mesmas.

- Adicionado esquema JSON na solicitacao a IA e validacao dos campos recebidos.
- Implementada deteccao de idioma do relato e geracao em portugues do Brasil,
  espanhol ou ingles, incluindo titulos e legendas padrao do Word.
- Adicionada recuperacao automatica com transcricao integral e releitura das
  imagens, mantendo os materiais originais em todas as tentativas.
- Removido o fallback que podia gerar um Word incompleto apenas com metadados.
  Em falha definitiva, o pacote permanece importado para nova tentativa.
- Corrigidos rotulos de modelos que podiam incorporar a inicial de `S/N` da
  linha seguinte no nome do arquivo, e reconhecimento de `agroNave 12W`.
- Resultado: 50 testes existentes e 39 testes adicionais aprovados.
- Tres chamadas reais a IA, com texto ficticio em portugues, espanhol e ingles,
  retornaram dados estruturados e idioma correto.
- DOCX e ZIP nos tres idiomas passaram na verificacao estrutural. Renderizacao
  visual indisponivel porque o runtime nao inclui LibreOffice.
- O pacote do tecnico argentino nao foi fornecido; o caso exato com seus
  audios/fotos ainda depende desse material para reproducao.
- Detalhes e instrucoes em `ATUALIZACAO_GERADOR_2026.10.05.01.md`.

## Historico da Auditoria de Campo

Data: 22/07/2026

Versao offline: 2026.07.22.01  
Versao APK Android: 1.0.18 (versionCode 19)

## Escopo Revalidado

- Coleta offline PWA para iPhone e iPad.
- Coleta offline embarcada no APK Android.
- Persistencia local de textos, audios, fotos, legendas, localizacao e assinaturas.
- Exportacao do Pacote Relatorio Offline.
- Compartilhamento no iPhone/iPad como ZIP para melhorar compatibilidade com WhatsApp, OneDrive e Arquivos.
- Compartilhamento no iPhone/iPad somente com arquivo anexado, sem texto/titulo adicional que gere `.txt` separado.
- Importacao online de pacote JSON ou ZIP.
- Geracao do Word e do ZIP final com pasta unica de fotos.
- Atualizacao de cache offline para evitar versoes antigas no iPad/iPhone.
- Selecao de ate dois tipos de atendimento no pacote offline e no gerador online.
- Validação/Homologação tratada como tipo exclusivo, sem combinacao com Treinamento.
- Novas coletas abrem sem tipo de atendimento pre-selecionado.

## Correcoes Desta Revisao

- A PWA passou a gerar um ZIP contendo o JSON original quando usar o compartilhamento/download web.
- O gerador online agora aceita `.json` e `.zip`.
- O ZIP importado e validado pelo gerador extrai somente o JSON interno da coleta offline.
- Foram adicionadas validacoes de tamanho e formato para ZIP corrompido, ZIP sem JSON e JSON interno grande demais.
- Textos do online foram ajustados de "JSON" para "pacote JSON ou ZIP" onde o tecnico interage com a tela.
- Removido texto/titulo do Web Share API no iPhone/iPad; o compartilhamento agora envia apenas `{ files: [...] }`.
- Cache da PWA atualizado:
  - GitHub Pages: `agres-pages-offline-v60`
  - Streamlit static offline: `agres-offline-v64`
  - Streamlit static coleta: `agres-coleta-v57`
- APK Android atualizado para `1.0.18`.
- Tipo de atendimento alterado de opcao unica para selecao de ate duas opcoes, mantendo compatibilidade com pacotes antigos.
- Regra aplicada: `Suporte + Treinamento` e `Instalacao + Treinamento` sao combinacoes permitidas; `Validacao/Homologacao` fica isolada.
- Corrigida a selecao de tipo de atendimento: o app nao marca mais `Suporte` automaticamente em coleta nova, permite corrigir clique acidental em `Validacao/Homologacao` e bloqueia exportacao sem tipo selecionado.
- Corrigido o parser da resposta da IA para recuperar JSON com quebras de linha/caracteres de controle dentro de campos técnicos, evitando erro na geração quando a IA retorna texto quase válido.
- Reforçada a extração visual/OCR das imagens de `2. Cabeçalho do Relatório - Equipamento Agres/Informações do Equipamento` e `3. Evidências Fotográficas - Equipamento Agres`, com priorização de modelo, número de série, versões de tela, ECU, SW/HW e compensador.
- Padronizada a leitura de modelos Agres em texto extraído de imagem, incluindo `AGRONAVE7` para `agroNave 7`, `ISOBOXSPRAYER` para `isoBox Sprayer` e modelos `ISO31OFP`, `ISO33H`, etc. como códigos limpos.
- Corrigida a exportacao offline para continuar gerando o pacote mesmo quando o salvamento local do IndexedDB falhar por armazenamento cheio ou indisponivel, usando os dados carregados na tela.
- Ajustada a IA para nao duplicar listas de configuracoes, calibracoes e parametros no campo `Relato`; o relato passa a manter apenas a narrativa técnica e, quando necessário, identificação essencial de equipamento como modelo, numero de serie e versoes.
- Corrigido o gerador online para tratar respostas vazias/sem JSON da IA: agora ele extrai texto alternativo da resposta, faz uma retentativa exigindo JSON valido e, se a IA ainda falhar, gera dados minimos a partir dos metadados/complemento da coleta para nao interromper a criacao do Word.
- Guia do iPad atualizado para explicar que o pacote pode sair como ZIP.

## Testes Executados Nesta Revalidacao

- Bateria automatizada ampliada de 50 testes executada em 22/07/2026.
- Resultado da bateria de 50 testes: 50 aprovados, 0 falhas.
- Validado caso real de resposta da IA com quebra de linha dentro do campo `equipamentos`.
- Validada padronizacao de dados técnicos extraídos por OCR para tela, ECU e modelo isoView.
- Validada protecao contra perda de dados na exportacao offline quando o salvamento local falha.
- Validado que configuracoes/calibracoes estruturadas nao sejam copiadas para o complemento do relato, mantendo somente dados essenciais de rastreabilidade do equipamento.
- Validada retentativa/fallback quando a IA nao retorna objeto JSON valido.
- Escopo da bateria ampliada: sintaxe Python, sintaxe JavaScript, service workers, PWA iPhone/iPad, pacote APK Android, permissões nativas, persistência offline, mídia, áudio, localização, assinatura, modelo Word, importação JSON/ZIP, geração online, ZIP final, ausência de `secrets.toml`, versões e referências antigas.
- PWA aberta por servidor local limpo em `http://127.0.0.1:8766/index.html`.
- Validado carregamento sem erros de console da PWA atual.
- Validada presenca do botao `Exportar Pacote Relatorio Offline`.
- Validada obrigatoriedade do `Tecnico Responsavel Agres` antes da exportacao.
- Validado fallback de exportacao gerando arquivo `.zip`:
  - Exemplo: `20260615_RELATORIO_ATIVIDADES_INSTALACAO_HENRIQUE.zip`
  - Link exibido: `baixar pacote ZIP`
- Validada ausencia da frase `Pacote JSON da coleta offline Agres.` nos arquivos ativos.
- Validado que nao ha `EXTRA_TEXT` no compartilhamento Android nem `text/title` no compartilhamento iPhone/iPad.
- Compilacao sintatica de `app.py` e `build_release_packages.py` concluida sem erros.
- Quatro copias do HTML offline sincronizadas com o mesmo hash:
  - `docs/index.html`
  - `static/offline/index.html`
  - `static/coleta/index.html`
  - `android-apk/app/src/main/assets/offline/index.html`
- Service workers atualizados.
- Pacotes finais recriados e testados por integridade ZIP.
- Conferido que `secrets.toml` nao entrou em nenhum pacote final.

## Pacotes de Entrega Gerados

- `arquivos_finais_github.zip`: projeto completo para GitHub/Streamlit.
- `agres_offline_android_project.zip`: projeto Android para gerar APK pelo GitHub Actions.
- `agres_offline_iphone_ipad_pwa.zip`: PWA iPhone/iPad para publicar pelo GitHub Pages.
- `MANUAL_UTILIZACAO_RELATORIOS_TECNICOS_AGRES_ABNT_1.0.18.docx`: manual de uso.

## Observacoes Importantes

- No iPhone/iPad, o menu de compartilhamento depende dos aplicativos instalados e das extensoes aceitas por cada app. Usar ZIP aumenta a chance de aparecer WhatsApp, OneDrive e Arquivos.
- O pacote ZIP gerado pelo iPad/iPhone pode ser importado diretamente no gerador online.
- O JSON original continua dentro do ZIP, preservando compatibilidade e rastreabilidade.
- Apos subir no GitHub, abrir a PWA uma vez com internet para atualizar o cache. Se o iPad ainda abrir a versao antiga, remover o icone antigo da Tela de Inicio e adicionar novamente pelo link publicado.

## Recomendacao

Liberar esta versao para piloto controlado com tecnicos em Android APK e iPhone/iPad PWA, mantendo a regra: nao limpar a coleta antes de confirmar que o pacote foi importado no online e que o Word final foi gerado.

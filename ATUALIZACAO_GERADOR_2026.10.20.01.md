# Atualizacao do Gerador Online

Data: 20/10/2026
Versao: 2026.10.20.01

## Publicar

Extraia `atualizacao_gerador_online_2026.10.20.01.zip` e substitua `app.py` e
`requirements.txt` na raiz do GitHub. O requirements acrescenta Shapely 2.1.2.
Aguarde a atualizacao do Streamlit e confira a versao no rodape.

Somente o gerador online mudou. Nao e necessario gerar APK ou reinstalar a
PWA. Pacotes offline ja exportados continuam compativeis.

## Municipio e UF

- Coordenadas nao eram convertidas em municipio/UF, deixando o nome do arquivo
  com LOCAL_NAO_INFORMADO_UF quando o audio nao informava a cidade.
- Agora o gerador baixa malhas e nomes oficiais do IBGE e calcula localmente
  qual municipio contem o ponto. As coordenadas nao sao enviadas ao IBGE.
- As malhas publicas ficam em cache do Streamlit por 24 horas, compartilhado
  entre sessoes. Requests possuem timeout e limite de tamanho.
- O municipio/UF entra no campo Cliente e Local e no nome do Word/ZIP.
  O nome do cliente e as coordenadas originais sao preservados.
- Suporta coordenadas decimais e links Google Maps com pin ou query de
  coordenadas. Um centro de visualizacao @lat,lon nao e usado como pin.
- A consulta por malhas e limitada ao Brasil. Fora do Brasil, ou sem resultado
  confiavel, mantem os dados existentes do relato, sem inventar cidade.
- Uma falha no IBGE nao bloqueia o Word; a interface avisa que nao confirmou
  municipio/UF e preserva as coordenadas. Malhas simplificadas podem apresentar
  incerteza em pontos muito proximos a limites municipais.

Fontes oficiais:
https://servicodados.ibge.gov.br/api/docs/malhas?versao=3
https://servicodados.ibge.gov.br/api/docs/localidades

## Identificadores da Tela

- A leitura inicial da foto de cabecalho e comparada a uma leitura estruturada
  separada. Havendo divergencia, uma terceira leitura pode desempatar.
- Valores que coincidem em pelo menos duas leituras sao preservados apos a
  redacao, sem converter versao ou numero de serie para numeros.
- Campos de identificacao permanecem associados a tela correspondente. Uma
  correcao na versao da tela nao altera automaticamente o SW de uma ECU.
- Se as leituras divergirem e nao houver confirmacao, o valor nao e apresentado
  como certeza. Essa protecao nao garante OCR perfeito: leituras podem concordar
  em um erro e fotos ruins continuam limitando a identificacao.
- Corrigida a confusao O/zero nos modelos conhecidos ISO31OFP/ISO32OFP.
  A normalizacao de modelo nao e aplicada a series e versoes.
- As verificacoes acrescentam ate duas chamadas a IA quando o cabecalho
  possui identificadores legiveis. O faturamento do Gemini deve estar ativo.

## Validacao

- Importacao real: seis audios, 45 fotos e nenhuma assinatura, sem perdas.
- Reproducao com Gemini: versao da tela 03.99.65 confirmada, municipio/UF
  identificado pelas malhas oficiais e Word/ZIP gerados com todas as fotos.
- Uma copia do relatorio ja entregue foi corrigida somente nos dois campos
  apontados, mantendo relato e fotos originais; conferida no Microsoft Word
  e nas imagens renderizadas das 27 paginas. A diagramacao original foi mantida.
- 120 testes automatizados aprovados: 50 da auditoria existente, 47 do gerador
  multilingue e 23 de localizacao e identificadores.
- Os testes automatizados e os dados privados de validacao nao sao uma garantia
  de ausencia de bugs ou de exatidao de toda a transcricao tecnica.
- Dados reais, fotos, audios e Secrets nao sao incluidos nos pacotes de codigo.

Para repetir os testes locais:

```text
python tools/audit_project_50_tests.py
python tools/test_online_multilingual.py
python tools/test_location_identification.py
```

O modo `--live` de `tools/validate_offline_package.py` envia os materiais ao
Gemini e consome a cota configurada. Use somente com autorizacao para o pacote.

# Extra-o — extração SIA/SUS (produção ambulatorial)

Scripts de extração de dados do DATASUS para as unidades da rede SMS Rio
(hospitais, maternidades, UPAs, CERs e PADIs — lista da aba `unidades` da
planilha `SIASUS_PA_RJ_2021_2026.xlsx`).

## `gera_planilha_2020_2026.py`

Adiciona o ano de **2020** à planilha `SIASUS_PA_RJ_2021_2026.xlsx`,
gerando **a mesma planilha** (mesmas 8 abas, mesmo layout, dados de
2021–2026 intocados) com as colunas `2020-01` … `2020-12` inseridas antes
de `2021-01`:

| aba | conteúdo |
|---|---|
| `quantidade_produzida` | soma de `PA_QTDPRO` por CNES × mês |
| `quantidade_aprovada` | soma de `PA_QTDAPR` |
| `valor_produzido` | soma de `PA_VALPRO` (R$) |
| `valor_aprovado` | soma de `PA_VALAPR` (R$) |
| `por_carater` | `PA_QTDPRO` por caráter de atendimento (`PA_CATEND`) |
| `por_grupo_proc` | `PA_QTDPRO` por grupo SIGTAP (2 primeiros dígitos de `PA_PROC_ID`) |
| `unidades` | inalterada |
| `dados_long` | base longa com as linhas de 2020 intercaladas (ordem CNES × mês) |

A metodologia segue a nota da planilha original: colunas = **competência de
realização** (`PA_CMP`). Como a produção pode ser apresentada com atraso
(3 meses regulares, até 18 em casos especiais), o script baixa os arquivos
mensais de processamento (`PA_MVM`) de `2020-01` até `--mvm-fim`
(padrão `2021-06`) e filtra `PA_CMP` dentro de 2020 — o mesmo racional do
pacote `microdatasus` do R usado na extração original, acessando o mesmo
FTP público do DATASUS.

### Como rodar

```bash
pip install openpyxl pyreaddbc dbfread numpy

python gera_planilha_2020_2026.py --original SIASUS_PA_RJ_2021_2026.xlsx
# saída: SIASUS_PA_RJ_2020_2026.xlsx
```

Opções úteis:

- `--mvm-fim 2022-06` — estende a janela de apresentação tardia para
  cobrir os casos especiais de 18 meses (download maior).
- `--pular-download` — remonta a planilha a partir do checkpoint
  (`agregados_2020.json`), sem acessar o FTP.
- `--cache-dir` / `--checkpoint` / `--saida` — caminhos alternativos.
- `--transporte auto|http|ftp` — espelho HTTP(S) do FTP do DATASUS com
  fallback para FTP porta 21 (padrão `auto`).
- `--paralelo N` — arquivos baixados/processados ao mesmo tempo
  (padrão min(4, CPUs)).
- `--leitor rapido|dbfread` — leitor dos DBF; `rapido` é vetorizado com
  numpy e cai sozinho para o `dbfread` se o arquivo fugir do layout.
- `--apagar-dbc` — apaga cada `.dbc` após processar (menos disco).

### Rodando pelo GitHub Actions

O workflow `.github/workflows/extrai_2020.yml` roda a extração inteira num
runner (que alcança o FTP do DATASUS), usando a cópia da planilha original
commitada neste branch, e publica os resultados em `saida/`
(`SIASUS_PA_RJ_2020_2026.xlsx`, `agregados_2020.json`, `log_extracao.txt`).
O cache de `.dbc` e o checkpoint vão para o cache do Actions, então um
re-run retoma de onde parou.

### Requisitos e comportamento

- Python 3.9+; ~4 GB livres em disco (os `.dbc` mensais do RJ viram `.dbf`
  temporários de até ~1,5 GB durante o processamento).
- Acesso a `ftp://ftp.datasus.gov.br` (porta 21). Em redes corporativas que
  bloqueiam FTP, rode em outra rede e leve o `agregados_2020.json` +
  `--pular-download`.
- **Retomável**: os `.dbc` ficam em cache e o progresso é salvo por mês no
  checkpoint; se a conexão cair, rode de novo que continua de onde parou.
- Tempo aproximado: 1 h a 2 h no total (maior parte é download do FTP do
  DATASUS, que costuma ser lento, + leitura dos DBF mês a mês).

### Validação sugerida

Depois de gerar, confira 1–2 unidades contra o TabNet do DATASUS
(Produção Ambulatorial > RJ > por Estabelecimento, competência 2020) —
ex.: CNES `2269724` (Hospital Municipal Nossa Senhora do Loreto).

Meses mais afetados pela pandemia (mar–jun/2020) tendem a ter produção
bem menor — queda esperada, não erro de extração.

# -*- coding: utf-8 -*-
"""
Adiciona o ano de 2020 à planilha SIASUS_PA_RJ_2021_2026.xlsx, gerando a
MESMA planilha (mesmas 8 abas, mesmo layout) com as colunas 2020-01..2020-12
inseridas antes de 2021-01: SIASUS_PA_RJ_2020_2026.xlsx.

Metodologia idêntica à da planilha original (nota das abas):
  - Fonte: SIA/SUS - Produção Ambulatorial (arquivos PA), DATASUS.
  - Colunas = competência de realização (PA_CMP). Como gestores podem
    apresentar produção com defasagem (3 meses regulares, até 18 em casos
    especiais), baixamos os arquivos de processamento (PA_MVM) de 2020-01 até
    --mvm-fim (padrão 2021-06) e filtramos PA_CMP dentro de 2020.
  - Unidades: as 61 unidades da aba "unidades" da planilha original.
  - quantidade_produzida = soma de PA_QTDPRO; quantidade_aprovada = PA_QTDAPR;
    valor_produzido = PA_VALPRO; valor_aprovado = PA_VALAPR.
  - por_carater: PA_QTDPRO somado por PA_CATEND; por_grupo_proc: PA_QTDPRO
    somado pelos 2 primeiros dígitos de PA_PROC_ID (grupo SIGTAP).

Uso:
  pip install openpyxl pyreaddbc dbfread
  python gera_planilha_2020_2026.py --original SIASUS_PA_RJ_2021_2026.xlsx

O download usa o FTP público do DATASUS (ftp.datasus.gov.br) — o mesmo
acessado pelo pacote microdatasus do R. Se a rede bloquear FTP (porta 21),
use --transporte http: o mesmo servidor publica os mesmos arquivos por
HTTP (porta 80). O padrão (--transporte auto) tenta FTP e cai para HTTP
sozinho. Os arquivos .dbc ficam em --cache-dir e o progresso é salvo em um
checkpoint (agregados_2020.json); se a execução cair, rode de novo que ela
retoma de onde parou.

Requisitos de máquina: ~4 GB livres em disco (os .dbc do RJ têm dezenas de
MB/mês e viram .dbf temporários de ~1 GB) e acesso à internet sem bloqueio
de FTP.
"""

import argparse
import ftplib
import json
import os
import re
import sys
import time
from datetime import datetime

MESES_2020 = [f"2020-{m:02d}" for m in range(1, 13)]

FTP_HOST = "ftp.datasus.gov.br"
FTP_DIR = "/dissemin/publicos/SIASUS/200801_/Dados"
HTTP_BASE = f"http://{FTP_HOST}{FTP_DIR}"

CAMPOS = ["PA_CODUNI", "PA_CMP", "PA_PROC_ID", "PA_CATEND",
          "PA_QTDPRO", "PA_QTDAPR", "PA_VALPRO", "PA_VALAPR"]

# Descrições usadas na planilha original
DESC_CARATER = {"01": "Eletivo", "02": "Urgência"}
DESC_GRUPO = {
    "01": "Ações de promoção e prevenção em saúde",
    "02": "Procedimentos com finalidade diagnóstica",
    "03": "Procedimentos clínicos",
    "04": "Procedimentos cirúrgicos",
    "05": "Transplantes de órgãos, tecidos e células",
    "06": "Medicamentos",
    "07": "Órteses, próteses e materiais especiais",
    "08": "Ações complementares da atenção à saúde",
    "09": "Procedimentos para Ofertas de Cuidados Integrados",
}

ABAS_METRICA = {  # aba -> índice em base[(cnes, per)] = [qtdpro, qtdapr, valpro, valapr]
    "quantidade_produzida": 0,
    "quantidade_aprovada": 1,
    "valor_produzido": 2,
    "valor_aprovado": 3,
}


def desc_carater(cod):
    return DESC_CARATER.get(cod, "Em branco" if cod == "" else f"Código {cod}")


def desc_grupo(cod):
    return DESC_GRUPO.get(cod, f"Grupo {cod}")


def meses_mvm(fim):
    """Competências de processamento (PA_MVM) de 2020-01 até `fim` (AAAA-MM)."""
    ano_f, mes_f = int(fim[:4]), int(fim[5:7])
    out = []
    ano, mes = 2020, 1
    while (ano, mes) <= (ano_f, mes_f):
        out.append((ano, mes))
        mes += 1
        if mes > 12:
            ano, mes = ano + 1, 1
    return out


# ---------------------------------------------------------------------------
# Etapa 1 — download do DATASUS e agregação
# ---------------------------------------------------------------------------

def conectar_ftp(timeout=300):
    ftp = ftplib.FTP(FTP_HOST, timeout=timeout)
    ftp.login()
    ftp.cwd(FTP_DIR)
    ftp.set_pasv(True)
    return ftp


def listar_arquivos_mes(listagem, ano, mes):
    """Arquivos PA do RJ de um mês de processamento (pode haver partes a, b, ...)."""
    yy, mm = f"{ano % 100:02d}", f"{mes:02d}"
    padrao = re.compile(rf"^PARJ{yy}{mm}[a-z]?\.dbc$", re.IGNORECASE)
    return sorted(n for n in listagem if padrao.match(n))


def baixar(ftp, nome, destino):
    tam_remoto = None
    try:
        tam_remoto = ftp.size(nome)
    except ftplib.all_errors:
        pass
    if os.path.exists(destino) and tam_remoto and os.path.getsize(destino) == tam_remoto:
        print(f"    {nome}: já em cache")
        return ftp
    for tentativa in range(1, 4):
        try:
            with open(destino + ".part", "wb") as f:
                ftp.retrbinary(f"RETR {nome}", f.write)
            os.replace(destino + ".part", destino)
            print(f"    {nome}: baixado ({os.path.getsize(destino)/1e6:.1f} MB)")
            return ftp
        except ftplib.all_errors as e:
            print(f"    {nome}: falha ({e}); tentativa {tentativa}/3")
            time.sleep(5 * tentativa)
            try:
                ftp.quit()
            except Exception:
                pass
            ftp = conectar_ftp()
    raise RuntimeError(f"não consegui baixar {nome} do FTP do DATASUS")


class DownloadFTP:
    """Transporte original: FTP público do DATASUS (porta 21)."""

    def __init__(self, timeout=300):
        self.ftp = conectar_ftp(timeout)

    def listar(self):
        return self.ftp.nlst()

    def baixar(self, nome, destino):
        self.ftp = baixar(self.ftp, nome, destino)

    def fechar(self):
        try:
            self.ftp.quit()
        except Exception:
            pass


class DownloadHTTP:
    """Mesmos arquivos e caminhos do FTP, servidos por HTTP (porta 80) — para
    redes que bloqueiam FTP. urllib respeita as variáveis de proxy do ambiente."""

    def __init__(self):
        import urllib.request
        self.abridor = urllib.request.build_opener()

    def _abrir(self, url_ou_req, timeout=300):
        return self.abridor.open(url_ou_req, timeout=timeout)

    def listar(self):
        try:
            with self._abrir(HTTP_BASE + "/", timeout=120) as r:
                html = r.read().decode("latin-1", "ignore")
            return sorted(set(re.findall(r"PARJ\d{4}[a-z]?\.dbc", html,
                                         re.IGNORECASE)))
        except Exception as e:
            print(f"  (não consegui listar o diretório por HTTP: {e}; "
                  f"vou sondar os nomes de arquivo mês a mês)")
            return []

    def _tamanho(self, nome):
        """None = não existe/erro; -1 = existe com tamanho desconhecido."""
        import urllib.error
        import urllib.request
        url = f"{HTTP_BASE}/{nome}"
        try:
            req = urllib.request.Request(url, method="HEAD")
            with self._abrir(req, timeout=60) as r:
                t = r.headers.get("Content-Length")
                return int(t) if t else -1
        except urllib.error.HTTPError as e:
            if e.code in (405, 501):  # servidor sem HEAD: 1 byte via Range
                try:
                    req = urllib.request.Request(url,
                                                 headers={"Range": "bytes=0-0"})
                    with self._abrir(req, timeout=60) as r:
                        cr = r.headers.get("Content-Range")  # bytes 0-0/1234
                        if cr and "/" in cr:
                            return int(cr.rsplit("/", 1)[1])
                        return -1
                except Exception:
                    return None
            return None
        except Exception:
            return None

    def sondar_mes(self, ano, mes):
        """Sem listagem de diretório: testa PARJ{aamm}.dbc e as partes a, b, ..."""
        yy, mm = f"{ano % 100:02d}", f"{mes:02d}"
        achados = []
        if self._tamanho(f"PARJ{yy}{mm}.dbc") is not None:
            achados.append(f"PARJ{yy}{mm}.dbc")
        for sufixo in "abcdefghijklmnopqrstuvwxyz":
            nome = f"PARJ{yy}{mm}{sufixo}.dbc"
            if self._tamanho(nome) is None:
                break
            achados.append(nome)
        return achados

    def baixar(self, nome, destino):
        tam_remoto = self._tamanho(nome)
        if (os.path.exists(destino) and tam_remoto and tam_remoto > 0
                and os.path.getsize(destino) == tam_remoto):
            print(f"    {nome}: já em cache")
            return
        url = f"{HTTP_BASE}/{nome}"
        for tentativa in range(1, 4):
            try:
                with self._abrir(url) as r, open(destino + ".part", "wb") as f:
                    while True:
                        bloco = r.read(1 << 20)
                        if not bloco:
                            break
                        f.write(bloco)
                baixado = os.path.getsize(destino + ".part")
                if tam_remoto and tam_remoto > 0 and baixado != tam_remoto:
                    raise IOError(f"tamanho divergente ({baixado} != {tam_remoto})")
                os.replace(destino + ".part", destino)
                print(f"    {nome}: baixado ({os.path.getsize(destino)/1e6:.1f} MB)")
                return
            except Exception as e:
                print(f"    {nome}: falha ({e}); tentativa {tentativa}/3")
                time.sleep(5 * tentativa)
        raise RuntimeError(f"não consegui baixar {nome} por HTTP do DATASUS")

    def fechar(self):
        pass


def num(v):
    if v is None or v == "":
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def dbc_para_dbf(caminho_dbc, caminho_dbf):
    """Descomprime .dbc -> .dbf com pyreaddbc; sem ele instalado, tenta o
    datasus-dbc (mesmo formato, wheels para outras versões de Python)."""
    try:
        from pyreaddbc import dbc2dbf
    except ImportError:
        from datasus_dbc import decompress
        decompress(caminho_dbc, caminho_dbf)
        return
    dbc2dbf(caminho_dbc, caminho_dbf)


def processar_dbc(caminho_dbc, cnes_set, base, carater, grupo):
    """Descomprime o .dbc, varre o .dbf e acumula nos dicionários de agregação."""
    from dbfread import DBF

    caminho_dbf = caminho_dbc[:-4] + ".dbf"
    dbc_para_dbf(caminho_dbc, caminho_dbf)
    n_lidos = n_usados = 0
    try:
        for r in DBF(caminho_dbf, encoding="latin-1", char_decode_errors="ignore"):
            n_lidos += 1
            cnes = str(r.get("PA_CODUNI") or "").strip()
            if cnes not in cnes_set:
                continue
            cmp_ = str(r.get("PA_CMP") or "").strip()
            if not (len(cmp_) == 6 and cmp_.startswith("2020")):
                continue
            per = f"{cmp_[:4]}-{cmp_[4:]}"
            qpro = num(r.get("PA_QTDPRO"))
            k = (cnes, per)
            ac = base.setdefault(k, [0.0, 0.0, 0.0, 0.0])
            ac[0] += qpro
            ac[1] += num(r.get("PA_QTDAPR"))
            ac[2] += num(r.get("PA_VALPRO"))
            ac[3] += num(r.get("PA_VALAPR"))
            cat = str(r.get("PA_CATEND") or "").strip()
            carater[(cnes, per, cat)] = carater.get((cnes, per, cat), 0.0) + qpro
            grp = str(r.get("PA_PROC_ID") or "").strip()[:2]
            grupo[(cnes, per, grp)] = grupo.get((cnes, per, grp), 0.0) + qpro
            n_usados += 1
    finally:
        os.remove(caminho_dbf)
    print(f"    {os.path.basename(caminho_dbc)}: {n_lidos:,} registros lidos, "
          f"{n_usados:,} das unidades acompanhadas com PA_CMP em 2020")


def chave_str(k):
    return "|".join(k)


def salvar_checkpoint(caminho, mvm_ok, base, carater, grupo):
    dados = {
        "gerado_em": datetime.now().strftime("%d/%m/%Y %H:%M"),
        "mvm_processados": sorted(mvm_ok),
        "base": {chave_str(k): v for k, v in base.items()},
        "carater": {chave_str(k): v for k, v in carater.items()},
        "grupo": {chave_str(k): v for k, v in grupo.items()},
    }
    tmp = caminho + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False)
    os.replace(tmp, caminho)


def carregar_checkpoint(caminho):
    with open(caminho, encoding="utf-8") as f:
        d = json.load(f)
    base = {tuple(k.split("|")): v for k, v in d["base"].items()}
    carater = {tuple(k.split("|")): v for k, v in d["carater"].items()}
    grupo = {tuple(k.split("|")): v for k, v in d["grupo"].items()}
    return set(d.get("mvm_processados", [])), base, carater, grupo


def escolher_transporte(transporte):
    down = None
    if transporte in ("auto", "ftp"):
        print(f"Conectando em ftp://{FTP_HOST}{FTP_DIR} ...")
        try:
            down = DownloadFTP(timeout=60 if transporte == "auto" else 300)
        except ftplib.all_errors as e:
            if transporte == "ftp":
                raise
            print(f"  FTP indisponível ({e}); caindo para HTTP.")
    if down is None:
        print(f"Acessando {HTTP_BASE} ...")
        down = DownloadHTTP()
    return down


def etapa_download(cnes_set, mvm_fim, cache_dir, checkpoint, transporte="auto"):
    os.makedirs(cache_dir, exist_ok=True)
    mvm_ok, base, carater, grupo = set(), {}, {}, {}
    if os.path.exists(checkpoint):
        mvm_ok, base, carater, grupo = carregar_checkpoint(checkpoint)
        print(f"Checkpoint encontrado: {len(mvm_ok)} meses já processados "
              f"({checkpoint})")

    pendentes = [(a, m) for a, m in meses_mvm(mvm_fim)
                 if f"{a}-{m:02d}" not in mvm_ok]
    if not pendentes:
        print("Todos os meses já estavam no checkpoint — nada a baixar.")
        return base, carater, grupo

    down = escolher_transporte(transporte)
    listagem = down.listar()
    print(f"{len(listagem)} arquivos listados no diretório do SIA/SUS.")

    for ano, mes in pendentes:
        rotulo = f"{ano}-{mes:02d}"
        arquivos = listar_arquivos_mes(listagem, ano, mes)
        if not arquivos and hasattr(down, "sondar_mes"):
            arquivos = down.sondar_mes(ano, mes)
        if not arquivos:
            print(f"  MVM {rotulo}: NENHUM arquivo PARJ encontrado — verifique no servidor.")
            continue
        print(f"  MVM {rotulo}: {len(arquivos)} arquivo(s): {', '.join(arquivos)}")
        for nome in arquivos:
            destino = os.path.join(cache_dir, nome)
            down.baixar(nome, destino)
            processar_dbc(destino, cnes_set, base, carater, grupo)
        mvm_ok.add(rotulo)
        salvar_checkpoint(checkpoint, mvm_ok, base, carater, grupo)
    down.fechar()
    return base, carater, grupo


# ---------------------------------------------------------------------------
# Etapa 2 — montagem da planilha (original + 2020)
# ---------------------------------------------------------------------------

def ler_unidades(wb):
    """Lê a aba 'unidades' (cabeçalho na linha 4): CNES -> nome_estab."""
    ws = wb["unidades"]
    unidades = {}
    for row in ws.iter_rows(min_row=5, max_col=2, values_only=True):
        if row[0] is None or str(row[0]).strip() == "":
            continue
        unidades[str(row[0]).strip()] = row[1]
    return unidades


def como_num(v):
    # a planilha original armazena tudo como número de ponto flutuante
    return round(float(v), 2)


def anotar_extracao(ws, ts):
    nota = ws.cell(row=2, column=1).value or ""
    ws.cell(row=2, column=1).value = f"{nota} Dados de 2020 extraídos em {ts}."


def ultima_linha_dados(ws, col=1):
    ultima = 4
    for row in ws.iter_rows(min_row=5, max_col=col, values_only=True):
        if row[0] is None or str(row[0]).strip() == "":
            break
        ultima += 1
    return ultima


def inserir_colunas_2020(ws, col_ini, valores_por_linha, ts):
    """Insere 12 colunas (2020-01..2020-12) em col_ini; valores_por_linha é
    função(linha) -> dict per->valor para aquela linha."""
    from openpyxl.utils import get_column_letter

    letra = get_column_letter(col_ini)
    # largura só se houver largura explícita na coluna original nessa posição
    largura = ws.column_dimensions[letra].width if letra in ws.column_dimensions else None
    ws.insert_cols(col_ini, 12)
    if largura:
        # as larguras ficam presas às letras; reaplica na faixa nova e na
        # coluna original deslocada
        for col in range(col_ini, col_ini + 13):
            ws.column_dimensions[get_column_letter(col)].width = largura
    for j, per in enumerate(MESES_2020):
        ws.cell(row=4, column=col_ini + j).value = per
    fim = ultima_linha_dados(ws)
    for linha in range(5, fim + 1):
        vals = valores_por_linha(linha)
        for j, per in enumerate(MESES_2020):
            ws.cell(row=linha, column=col_ini + j).value = como_num(vals.get(per, 0.0))
    anotar_extracao(ws, ts)


def montar_aba_metrica(wb, aba, idx, base, ts):
    ws = wb[aba]

    def valores(linha):
        cnes = str(ws.cell(row=linha, column=1).value).strip()
        return {per: base.get((cnes, per), [0, 0, 0, 0])[idx] for per in MESES_2020
                if (cnes, per) in base}

    inserir_colunas_2020(ws, 3, valores, ts)


def montar_aba_detalhe(wb, aba, agreg, fdesc, unidades, ts):
    """por_carater / por_grupo_proc: colunas A-D = CNES, nome, código, descrição."""
    ws = wb[aba]

    # combos existentes na planilha
    fim = ultima_linha_dados(ws)
    existentes = {}
    for linha in range(5, fim + 1):
        cnes = str(ws.cell(row=linha, column=1).value).strip()
        cod = str(ws.cell(row=linha, column=3).value).strip()
        existentes[(cnes, cod)] = linha

    # combos que só aparecem em 2020 -> inserir linha na posição ordenada
    novos = sorted({(c, cod) for (c, _, cod) in agreg} - set(existentes))
    n_meses_orig = ws.max_column - 4
    for cnes, cod in novos:
        destino = fim + 1
        for linha in range(5, fim + 1):
            k = (str(ws.cell(row=linha, column=1).value).strip(),
                 str(ws.cell(row=linha, column=3).value).strip())
            if k > (cnes, cod):
                destino = linha
                break
        ws.insert_rows(destino)
        ws.cell(row=destino, column=1).value = cnes
        ws.cell(row=destino, column=2).value = unidades.get(cnes)
        ws.cell(row=destino, column=3).value = cod
        ws.cell(row=destino, column=4).value = fdesc(cod)
        for c in range(5, 5 + n_meses_orig):
            ws.cell(row=destino, column=c).value = 0.0
        fim += 1

    def valores(linha):
        cnes = str(ws.cell(row=linha, column=1).value).strip()
        cod = str(ws.cell(row=linha, column=3).value).strip()
        return {per: agreg[(cnes, per, cod)] for per in MESES_2020
                if (cnes, per, cod) in agreg}

    inserir_colunas_2020(ws, 5, valores, ts)


def montar_dados_long(wb, base, unidades, ts):
    ws = wb["dados_long"]
    fim = ultima_linha_dados(ws)
    linhas = [[ws.cell(row=i, column=c).value for c in range(1, 8)]
              for i in range(5, fim + 1)]
    for (cnes, per), (qpro, qapr, vpro, vapr) in base.items():
        linhas.append([cnes, per, float(qpro), float(qapr),
                       round(float(vpro), 2), round(float(vapr), 2),
                       unidades.get(cnes)])
    linhas.sort(key=lambda r: (str(r[0]), str(r[1])))
    if fim >= 5:
        ws.delete_rows(5, fim - 4)
    for i, linha in enumerate(linhas, start=5):
        for c, v in enumerate(linha, start=1):
            ws.cell(row=i, column=c).value = v
    anotar_extracao(ws, ts)


def etapa_montagem(original, saida, base, carater, grupo):
    import openpyxl

    wb = openpyxl.load_workbook(original)
    faltam = [a for a in list(ABAS_METRICA) +
              ["por_carater", "por_grupo_proc", "unidades", "dados_long"]
              if a not in wb.sheetnames]
    if faltam:
        raise SystemExit(f"A planilha original não tem as abas esperadas: {faltam}")
    unidades = ler_unidades(wb)
    ts = datetime.now().strftime("%d/%m/%Y %H:%M")

    for aba, idx in ABAS_METRICA.items():
        montar_aba_metrica(wb, aba, idx, base, ts)
    montar_aba_detalhe(wb, "por_carater", carater, desc_carater, unidades, ts)
    montar_aba_detalhe(wb, "por_grupo_proc", grupo, desc_grupo, unidades, ts)
    montar_dados_long(wb, base, unidades, ts)

    wb.save(saida)
    print(f"\nPlanilha gerada: {saida}")
    print(f"  Unidades acompanhadas: {len(unidades)}")
    meses_com_dado = sorted({per for (_, per) in base})
    print(f"  Meses de 2020 com produção encontrada: {len(meses_com_dado)} "
          f"({', '.join(meses_com_dado)})" if meses_com_dado else
          "  ATENÇÃO: nenhum dado de 2020 encontrado para as unidades da lista.")


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[1])
    ap.add_argument("--original", default="SIASUS_PA_RJ_2021_2026.xlsx",
                    help="planilha original (padrão: SIASUS_PA_RJ_2021_2026.xlsx)")
    ap.add_argument("--saida", default="SIASUS_PA_RJ_2020_2026.xlsx",
                    help="arquivo de saída (padrão: SIASUS_PA_RJ_2020_2026.xlsx)")
    ap.add_argument("--mvm-fim", default="2021-06", metavar="AAAA-MM",
                    help="último mês de processamento (PA_MVM) a baixar; a produção "
                         "de 2020 pode ser apresentada com atraso, então baixamos "
                         "além de 2020-12 (padrão: 2021-06; use 2022-06 para cobrir "
                         "os casos especiais de 18 meses)")
    ap.add_argument("--cache-dir", default="cache_datasus",
                    help="pasta para os .dbc baixados (padrão: cache_datasus)")
    ap.add_argument("--checkpoint", default="agregados_2020.json",
                    help="arquivo de checkpoint da agregação (padrão: agregados_2020.json)")
    ap.add_argument("--transporte", choices=["auto", "ftp", "http"], default="auto",
                    help="acesso ao DATASUS: 'ftp' (porta 21), 'http' (porta 80, "
                         "para redes que bloqueiam FTP) ou 'auto' — tenta FTP e "
                         "cai para HTTP (padrão)")
    ap.add_argument("--pular-download", action="store_true",
                    help="não acessa o servidor; monta a planilha a partir do checkpoint")
    args = ap.parse_args()

    if not os.path.exists(args.original):
        raise SystemExit(f"Arquivo original não encontrado: {args.original}")

    import openpyxl
    wb = openpyxl.load_workbook(args.original, read_only=True)
    cnes_set = set(ler_unidades(wb))
    wb.close()
    print(f"{len(cnes_set)} unidades lidas da aba 'unidades' de {args.original}")

    if args.pular_download:
        if not os.path.exists(args.checkpoint):
            raise SystemExit(f"--pular-download exige checkpoint existente: {args.checkpoint}")
        _, base, carater, grupo = carregar_checkpoint(args.checkpoint)
    else:
        if not re.fullmatch(r"20\d\d-(0[1-9]|1[0-2])", args.mvm_fim) or args.mvm_fim < "2020-12":
            raise SystemExit("--mvm-fim deve ser AAAA-MM e >= 2020-12")
        base, carater, grupo = etapa_download(cnes_set, args.mvm_fim,
                                              args.cache_dir, args.checkpoint,
                                              args.transporte)

    etapa_montagem(args.original, args.saida, base, carater, grupo)


if __name__ == "__main__":
    main()

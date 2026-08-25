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
  pip install openpyxl pyreaddbc dbfread numpy
  python gera_planilha_2020_2026.py --original SIASUS_PA_RJ_2021_2026.xlsx

O download usa por padrão o espelho HTTPS do FTP público do DATASUS
(https://ftp.datasus.gov.br — os mesmos arquivos acessados pelo pacote
microdatasus do R), com vários arquivos em paralelo (--paralelo) e fallback
automático para FTP porta 21 (--transporte). A leitura dos DBF usa um
leitor vetorizado com numpy (--leitor rapido, com fallback automático para
o dbfread). Os arquivos .dbc ficam em --cache-dir e o progresso é salvo em
um checkpoint (agregados_2020.json); se a execução cair, rode de novo que
ela retoma de onde parou.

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

HTTP_BASES = ["https://ftp.datasus.gov.br" + FTP_DIR,
              "http://ftp.datasus.gov.br" + FTP_DIR]
HTTP_HEADERS = {"User-Agent": "Mozilla/5.0 (extracao SIA/SUS)"}


def conectar_ftp():
    ftp = ftplib.FTP(FTP_HOST, timeout=300)
    ftp.login()
    ftp.cwd(FTP_DIR)
    ftp.set_pasv(True)
    return ftp


def conectar_ftp_teimoso(tentativas=6):
    """O FTP do DATASUS limita conexões por IP; insiste com espera crescente."""
    erro = None
    for t in range(1, tentativas + 1):
        try:
            return conectar_ftp()
        except ftplib.all_errors as e:
            erro = e
            print(f"    conexão FTP falhou ({e}); tentativa {t}/{tentativas}",
                  flush=True)
            time.sleep(min(60, 10 * t))
    raise RuntimeError(f"não consegui conectar no FTP do DATASUS: {erro}")


def listar_arquivos_mes(listagem, ano, mes):
    """Arquivos PA do RJ de um mês de processamento (pode haver partes a, b, ...)."""
    yy, mm = f"{ano % 100:02d}", f"{mes:02d}"
    padrao = re.compile(rf"^PARJ{yy}{mm}[a-z]?\.dbc$", re.IGNORECASE)
    return sorted(n for n in listagem if padrao.match(n))


def listar_http():
    """Listagem do diretório de dados pelo espelho HTTP(S) do FTP do DATASUS.
    Devolve (nomes, base_que_funcionou)."""
    import urllib.request
    erro = None
    for base in HTTP_BASES:
        try:
            req = urllib.request.Request(base + "/", headers=HTTP_HEADERS)
            with urllib.request.urlopen(req, timeout=45) as resp:
                html = resp.read().decode("latin-1", "ignore")
            nomes = sorted({m.group(0) for m in
                            re.finditer(r"PA[A-Z]{2}\d{4}[a-z]?\.dbc", html,
                                        re.IGNORECASE)})
            if nomes:
                return nomes, base
            erro = RuntimeError("listagem sem arquivos PA*.dbc")
        except Exception as e:
            erro = e
    raise RuntimeError(f"listagem HTTP indisponível: {erro}")


def baixar_http(nome, destino, base):
    """Baixa um arquivo pelo espelho HTTP(S). O rename só acontece com o download
    completo, então um arquivo presente no cache está sempre íntegro."""
    import urllib.request
    if os.path.exists(destino) and os.path.getsize(destino) > 0:
        print(f"    {nome}: já em cache", flush=True)
        return
    url = f"{base}/{nome}"
    erro = None
    for tentativa in range(1, 4):
        try:
            req = urllib.request.Request(url, headers=HTTP_HEADERS)
            with urllib.request.urlopen(req, timeout=600) as resp, \
                    open(destino + ".part", "wb") as f:
                esperado = int(resp.headers.get("Content-Length") or 0)
                while True:
                    bloco = resp.read(1 << 20)
                    if not bloco:
                        break
                    f.write(bloco)
            if esperado and os.path.getsize(destino + ".part") != esperado:
                raise RuntimeError(f"tamanho baixado != Content-Length ({esperado})")
            os.replace(destino + ".part", destino)
            print(f"    {nome}: baixado ({os.path.getsize(destino)/1e6:.1f} MB)",
                  flush=True)
            return
        except Exception as e:
            erro = e
            print(f"    {nome}: falha HTTP ({e}); tentativa {tentativa}/3", flush=True)
            time.sleep(5 * tentativa)
    raise RuntimeError(f"não consegui baixar {nome} via HTTP: {erro}")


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
            print(f"    {nome}: falha ({e}); tentativa {tentativa}/3", flush=True)
            time.sleep(5 * tentativa)
            try:
                ftp.quit()
            except Exception:
                pass
            ftp = conectar_ftp_teimoso()
    raise RuntimeError(f"não consegui baixar {nome} do FTP do DATASUS")


def num(v):
    if v is None or v == "":
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def _fundir_base(dst, parcial):
    for k, v in parcial.items():
        ac = dst.setdefault(k, [0.0, 0.0, 0.0, 0.0])
        for j in range(4):
            ac[j] += v[j]


def _fundir_soma(dst, parcial):
    for k, v in parcial.items():
        dst[k] = dst.get(k, 0.0) + v


def agregar_dbfread(caminho_dbf, cnes_set):
    """Leitor original (dbfread, linha a linha). Devolve agregados parciais."""
    from dbfread import DBF

    base, carater, grupo = {}, {}, {}
    n_lidos = n_usados = 0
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
    return base, carater, grupo, n_lidos, n_usados


def _cabecalho_dbf(caminho_dbf):
    """(n_registros, tam_cabecalho, tam_registro, campos[(nome, tipo, tamanho)])."""
    with open(caminho_dbf, "rb") as f:
        cab = f.read(32)
        if len(cab) < 32:
            raise RuntimeError("DBF truncado")
        n_reg = int.from_bytes(cab[4:8], "little")
        tam_cab = int.from_bytes(cab[8:10], "little")
        tam_reg = int.from_bytes(cab[10:12], "little")
        n_campos = (tam_cab - 33) // 32
        if n_campos <= 0:
            raise RuntimeError("cabeçalho DBF sem campos")
        campos = []
        for _ in range(n_campos):
            d = f.read(32)
            if len(d) < 32:
                raise RuntimeError("cabeçalho DBF truncado")
            nome = d[:11].split(b"\x00")[0].decode("ascii", "ignore").strip()
            campos.append((nome, chr(d[11]), d[16]))
    if sum(t for _, _, t in campos) + 1 != tam_reg:
        raise RuntimeError("layout DBF inesperado (campos não fecham com o registro)")
    return n_reg, tam_cab, tam_reg, campos


def agregar_rapido(caminho_dbf, cnes_set, registros_por_bloco=250_000):
    """Leitor vetorizado: numpy sobre os campos de largura fixa do DBF.

    Produz os mesmos agregados de agregar_dbfread (mesmos filtros e somas);
    qualquer coisa fora do esperado no arquivo levanta exceção e o chamador
    cai para o leitor original."""
    import numpy as np

    n_reg, tam_cab, tam_reg, campos = _cabecalho_dbf(caminho_dbf)
    presentes = {n for n, _, _ in campos}
    faltando = [c for c in CAMPOS if c not in presentes]
    if faltando:
        raise RuntimeError(f"campos ausentes no DBF: {faltando}")

    dt = np.dtype([("_del", "S1")] + [(n, f"S{t}") for n, _, t in campos])
    if dt.itemsize != tam_reg:
        raise RuntimeError("dtype numpy não fecha com o tamanho do registro")

    cnes_ord = sorted(cnes_set)
    tam_cnes = max(max((len(c) for c in cnes_ord), default=7),
                   dt["PA_CODUNI"].itemsize)
    cnes_arr = np.array(cnes_ord, dtype=f"S{tam_cnes}")

    base, carater, grupo = {}, {}, {}
    n_fisicos = n_lidos = n_usados = 0

    def flt(rec, campo):
        v = np.char.strip(rec[campo])
        v = np.where(v == b"", b"0", v)
        return v.astype(np.float64)

    with open(caminho_dbf, "rb") as f:
        f.seek(tam_cab)
        resto = b""
        while n_fisicos < n_reg:
            bloco = resto + f.read(registros_por_bloco * tam_reg)
            n = min(len(bloco) // tam_reg, n_reg - n_fisicos)
            if n == 0:
                break
            resto = bloco[(len(bloco) // tam_reg) * tam_reg:]
            rec = np.frombuffer(bloco[:n * tam_reg], dtype=dt)
            n_fisicos += n

            rec = rec[rec["_del"] == b" "]     # dbfread também pula deletados
            n_lidos += int(rec.size)
            if rec.size:
                cod = np.char.strip(rec["PA_CODUNI"]).astype(f"S{tam_cnes}")
                rec = rec[np.isin(cod, cnes_arr)]
            if rec.size:
                cmp_ = np.char.strip(rec["PA_CMP"])
                rec = rec[(cmp_ >= b"202001") & (cmp_ <= b"202012")]
            if rec.size == 0:
                continue
            n_usados += int(rec.size)

            qpro = flt(rec, "PA_QTDPRO")
            somas = [qpro, flt(rec, "PA_QTDAPR"),
                     flt(rec, "PA_VALPRO"), flt(rec, "PA_VALAPR")]
            cnes_b = np.char.strip(rec["PA_CODUNI"])
            per_b = np.char.strip(rec["PA_CMP"])
            cat_b = np.char.strip(rec["PA_CATEND"])
            grp_b = np.char.strip(rec["PA_PROC_ID"]).astype("S2")

            k1 = np.char.add(np.char.add(cnes_b, b"|"), per_b)
            uk, inv = np.unique(k1, return_inverse=True)
            acs = [np.bincount(inv, weights=w, minlength=len(uk)) for w in somas]
            for i, chave in enumerate(uk.tolist()):
                cnes, aaaamm = chave.decode("latin-1").split("|")
                per = f"{aaaamm[:4]}-{aaaamm[4:]}"
                ac = base.setdefault((cnes, per), [0.0, 0.0, 0.0, 0.0])
                for j in range(4):
                    ac[j] += float(acs[j][i])

            for sufixo, destino in ((cat_b, carater), (grp_b, grupo)):
                k2 = np.char.add(np.char.add(k1, b"|"), sufixo)
                uk2, inv2 = np.unique(k2, return_inverse=True)
                soma = np.bincount(inv2, weights=qpro, minlength=len(uk2))
                for i, chave in enumerate(uk2.tolist()):
                    cnes, aaaamm, cod = chave.decode("latin-1").split("|")
                    per = f"{aaaamm[:4]}-{aaaamm[4:]}"
                    destino[(cnes, per, cod)] = (destino.get((cnes, per, cod), 0.0)
                                                 + float(soma[i]))

    return base, carater, grupo, n_lidos, n_usados


def processar_dbc(caminho_dbc, cnes_set, leitor="rapido", apagar_dbc=False):
    """Descomprime o .dbc, agrega e devolve (base, carater, grupo, lidos, usados)."""
    from pyreaddbc import dbc2dbf

    caminho_dbf = caminho_dbc[:-4] + ".dbf"
    dbc2dbf(caminho_dbc, caminho_dbf)
    try:
        if leitor == "rapido":
            try:
                resultado = agregar_rapido(caminho_dbf, cnes_set)
            except Exception as e:
                print(f"    {os.path.basename(caminho_dbc)}: leitor rápido "
                      f"indisponível ({e}); usando dbfread", flush=True)
                resultado = agregar_dbfread(caminho_dbf, cnes_set)
        else:
            resultado = agregar_dbfread(caminho_dbf, cnes_set)
    finally:
        if os.path.exists(caminho_dbf):
            os.remove(caminho_dbf)
    if apagar_dbc:
        os.remove(caminho_dbc)
    _, _, _, n_lidos, n_usados = resultado
    print(f"    {os.path.basename(caminho_dbc)}: {n_lidos:,} registros lidos, "
          f"{n_usados:,} das unidades acompanhadas com PA_CMP em 2020", flush=True)
    return resultado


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


def _tarefa_http(args):
    """Worker de processo (transporte HTTP): baixa se preciso e agrega."""
    nome, cache_dir, cnes_list, leitor, apagar_dbc, base_http = args
    destino = os.path.join(cache_dir, nome)
    baixar_http(nome, destino, base_http)
    base, carater, grupo, _, _ = processar_dbc(destino, set(cnes_list),
                                               leitor=leitor, apagar_dbc=apagar_dbc)
    return nome, base, carater, grupo


def _tarefa_processar(args):
    """Worker de processo: só agrega um .dbc já baixado."""
    destino, cnes_list, leitor, apagar_dbc = args
    base, carater, grupo, _, _ = processar_dbc(destino, set(cnes_list),
                                               leitor=leitor, apagar_dbc=apagar_dbc)
    return os.path.basename(destino), base, carater, grupo


def etapa_download(cnes_set, mvm_fim, cache_dir, checkpoint, transporte="auto",
                   paralelo=4, leitor="rapido", apagar_dbc=False):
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

    listagem, base_http, transporte_efetivo, ftp_conn = None, None, None, None
    if transporte in ("auto", "http"):
        try:
            listagem, base_http = listar_http()
            transporte_efetivo = "http"
            print(f"Transporte HTTP: {len(listagem)} arquivos PA listados em "
                  f"{base_http}/")
        except Exception as e:
            print(f"Listagem HTTP falhou ({e}).")
            if transporte == "http":
                raise
            print("Caindo para FTP porta 21.")
    if listagem is None:
        print(f"Conectando em ftp://{FTP_HOST}{FTP_DIR} ...")
        ftp_conn = conectar_ftp_teimoso()
        listagem = ftp_conn.nlst()
        transporte_efetivo = "ftp"
        print(f"Transporte FTP: {len(listagem)} arquivos no diretório do SIA/SUS "
              f"(o servidor limita conexões por IP: download serial em 1 conexão, "
              f"processamento em {max(1, paralelo)} processos).")

    por_mes, fila = {}, []
    for ano, mes in pendentes:
        rotulo = f"{ano}-{mes:02d}"
        arquivos = listar_arquivos_mes(listagem, ano, mes)
        if not arquivos:
            print(f"  MVM {rotulo}: NENHUM arquivo PARJ na listagem — verifique "
                  f"no servidor.")
            continue
        print(f"  MVM {rotulo}: {len(arquivos)} arquivo(s): {', '.join(arquivos)}")
        por_mes[rotulo] = set(arquivos)
        fila.extend((rotulo, nome) for nome in arquivos)

    if not fila:
        return base, carater, grupo

    from concurrent.futures import ProcessPoolExecutor, as_completed
    cnes_list = sorted(cnes_set)
    pendencia_mes = dict(por_mes)
    parciais_mes = {r: ({}, {}, {}) for r in por_mes}

    def registrar(fut, rotulo, nome):
        # uma exceção aqui aborta o run; meses completos ficam no checkpoint
        _, pb, pc, pg = fut.result()
        pm = parciais_mes[rotulo]
        _fundir_base(pm[0], pb)
        _fundir_soma(pm[1], pc)
        _fundir_soma(pm[2], pg)
        pendencia_mes[rotulo] = pendencia_mes[rotulo] - {nome}
        if not pendencia_mes[rotulo]:
            _fundir_base(base, pm[0])
            _fundir_soma(carater, pm[1])
            _fundir_soma(grupo, pm[2])
            del parciais_mes[rotulo]
            mvm_ok.add(rotulo)
            salvar_checkpoint(checkpoint, mvm_ok, base, carater, grupo)
            print(f"  MVM {rotulo}: concluído e salvo no checkpoint", flush=True)

    with ProcessPoolExecutor(max_workers=max(1, paralelo)) as pool:
        futuros = {}
        if transporte_efetivo == "http":
            for rotulo, nome in fila:
                fut = pool.submit(_tarefa_http, (nome, cache_dir, cnes_list,
                                                 leitor, apagar_dbc, base_http))
                futuros[fut] = (rotulo, nome)
        else:
            for rotulo, nome in fila:
                destino = os.path.join(cache_dir, nome)
                if os.path.exists(destino) and os.path.getsize(destino) > 0:
                    print(f"    {nome}: já em cache", flush=True)
                else:
                    if ftp_conn is None:
                        ftp_conn = conectar_ftp_teimoso()
                    ftp_conn = baixar(ftp_conn, nome, destino)
                fut = pool.submit(_tarefa_processar, (destino, cnes_list,
                                                      leitor, apagar_dbc))
                futuros[fut] = (rotulo, nome)
                for pronto in [f for f in futuros if f.done()]:
                    registrar(pronto, *futuros.pop(pronto))
        if ftp_conn is not None:
            try:
                ftp_conn.quit()
            except Exception:
                pass
        for fut in as_completed(list(futuros)):
            registrar(fut, *futuros.pop(fut))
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
    ap.add_argument("--pular-download", action="store_true",
                    help="não acessa o FTP; monta a planilha a partir do checkpoint")
    ap.add_argument("--transporte", choices=["auto", "http", "ftp"], default="auto",
                    help="acesso ao DATASUS: espelho HTTPS do FTP, FTP porta 21, ou "
                         "auto = HTTPS com fallback para FTP (padrão)")
    ap.add_argument("--paralelo", type=int, default=min(4, os.cpu_count() or 1),
                    help="arquivos baixados/processados em paralelo no transporte "
                         "HTTPS (padrão: min(4, CPUs))")
    ap.add_argument("--leitor", choices=["rapido", "dbfread"], default="rapido",
                    help="leitor dos DBF: 'rapido' (numpy vetorizado, com fallback "
                         "automático) ou 'dbfread' (original)")
    ap.add_argument("--apagar-dbc", action="store_true",
                    help="remove cada .dbc do cache após processá-lo (economiza disco)")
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
                                              transporte=args.transporte,
                                              paralelo=args.paralelo,
                                              leitor=args.leitor,
                                              apagar_dbc=args.apagar_dbc)

    etapa_montagem(args.original, args.saida, base, carater, grupo)


if __name__ == "__main__":
    main()

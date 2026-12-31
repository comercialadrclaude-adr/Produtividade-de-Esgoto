# -*- coding: utf-8 -*-
"""Leitura rápida de .xlsx, com o mesmo resultado da leitura pelo openpyxl (31/12/2026).

- `comeco`: só as primeiras linhas (para achar o cabeçalho), sem abrir a planilha inteira.
- `le` e `livro`: pandas com o calamine (leitor que já vem no Pyodide, várias vezes mais rápido que o openpyxl).
- `tres_ou_mais_colunas`: planilha enorme (centenas de colunas) lida em partes, só as colunas pedidas.
Todas devolvem None quando o arquivo não é um caso garantido (sem o calamine, formato fora do padrão, planilha grande demais
para a memória, algum detalhe que os dois leitores tratam diferente): quem chama segue então pelo openpyxl, como antes.
O arquivo é o mesmo nos painéis de Prévia (Interior e Leste), Corte e Produtividade de Esgoto.
"""
import html
import io
import os
import re
import zipfile

import pandas as pd

LIMITE_XML = 250 * 1024 * 1024                       # soma das abas descompactadas: acima disso não cabe na memória do navegador
_BLOCO = 4 << 20
_DURACAO = re.compile(rb'formatCode="[^"]*\[(?:h+|m+|s+)\]', re.I)   # [h]:mm vira texto diferente em cada leitor
_ESCAPE = b"x005F_"                                  # o openpyxl tira este escape do Excel; o calamine não
_ABA = re.compile(r"xl/worksheets/[^/]+\.xml$")
_guardado = {"chave": None, "livro": None}


def _procura(z, nome, trecho):
    with z.open(nome) as f:
        resto = b""
        while True:
            bloco = f.read(_BLOCO)
            if not bloco:
                return False
            if trecho in resto + bloco:
                return True
            resto = bloco[-len(trecho):]


def _serve(caminho):
    with zipfile.ZipFile(caminho) as z:
        infos = {i.filename: i for i in z.infolist()}
        if "xl/workbook.xml" not in infos or any(n.startswith("/") or "\\" in n for n in infos):
            return False
        abas = [n for n in infos if _ABA.match(n)]
        if sum(infos[n].file_size for n in abas) > LIMITE_XML:
            return False
        if "xl/styles.xml" in infos and _DURACAO.search(z.read("xl/styles.xml")):
            return False
        textos = [n for n in infos if n == "xl/sharedStrings.xml"] + abas
        return not any(_procura(z, n, _ESCAPE) for n in textos)


def livro(caminho):
    """pd.ExcelFile aberto pelo calamine, ou None. O último fica guardado: achar o cabeçalho e ler a planilha abre uma vez só."""
    if not isinstance(caminho, str) or not caminho.lower().endswith((".xlsx", ".xlsm")):
        return None
    try:
        st = os.stat(caminho)
        chave = (os.path.abspath(caminho), st.st_size, st.st_mtime_ns)
        if _guardado["chave"] != chave:
            solta()
            aberto = pd.ExcelFile(caminho, engine="calamine") if _serve(caminho) else None
            _guardado.update(chave=chave, livro=aberto)
        return _guardado["livro"]
    except Exception:                                # sem o calamine ou arquivo que ele não abre
        return None


def solta():
    """Esquece o último arquivo aberto (libera a memória)."""
    _guardado.update(chave=None, livro=None)


def le(caminho, **opcoes):
    """Como pd.read_excel(caminho, engine="openpyxl", **opcoes), ou None se o arquivo tiver de ir pelo openpyxl."""
    if opcoes.get("nrows") is not None and isinstance(opcoes.get("sheet_name", 0), (int, str)) and isinstance(opcoes.get("header", 0), (int, type(None))):
        mini = comeco(caminho, opcoes.get("sheet_name", 0), (opcoes.get("header", 0) or 0) + opcoes["nrows"] + 40)
        if mini is not None:                         # o mesmo openpyxl, sobre uma cópia só com as primeiras linhas
            return pd.read_excel(mini, engine="openpyxl", **opcoes)
        return None
    aberto = livro(caminho)
    if aberto is None:
        return None
    try:
        return aberto.parse(**{"sheet_name": 0, **opcoes})
    except Exception:                                # a mensagem de erro de sempre vem do openpyxl
        return None


# ---------- planilha enorme, em partes ----------
_CEL = re.compile(rb'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
_SI = re.compile(rb"<si>(.*?)</si>|<si/>", re.S)
_T = re.compile(rb"<t(?:\s[^>]*)?>(.*?)</t>", re.S)
_RPH = re.compile(rb"<rPh\b.*?</rPh>", re.S)
_V = re.compile(rb"<v>(.*?)</v>", re.S)


def _texto(xml):
    if b"<rPh" in xml:
        xml = _RPH.sub(b"", xml)
    t = b"".join(_T.findall(xml)).decode("utf-8").replace("\r\n", "\n").replace("\r", "\n")
    return (html.unescape(t) if "&" in t else t).replace("x005F_", "")


def _blocos(z, nome, fecho):
    """Pedaços do XML que terminam sempre em `fecho`."""
    with z.open(nome) as f:
        resto = b""
        while True:
            bloco = f.read(_BLOCO)
            buf = resto + bloco
            fim = buf.rfind(fecho)
            if fim >= 0:
                fim += len(fecho)
                yield buf[:fim]
                resto = buf[fim:]
            else:
                resto = buf
            if not bloco:
                return


def _abas(z):
    """[(nome, parte do zip)] das planilhas, na ordem do arquivo."""
    rels = {}
    for m in re.finditer(r"<Relationship\b[^>]*>", z.read("xl/_rels/workbook.xml.rels").decode("utf-8")):
        i, t = re.search(r'\bId="([^"]+)"', m.group(0)), re.search(r'\bTarget="([^"]+)"', m.group(0))
        rels[i.group(1)] = t.group(1)
    abas = []
    for m in re.finditer(r"<sheet\b[^>]*>", z.read("xl/workbook.xml").decode("utf-8")):
        nome, i = re.search(r'\bname="([^"]*)"', m.group(0)), re.search(r'\br:id="([^"]+)"', m.group(0))
        alvo = rels[i.group(1)]
        alvo = alvo[1:] if alvo.startswith("/") else "xl/" + alvo
        if _ABA.match(alvo):
            abas.append((html.unescape(nome.group(1)), alvo))
    return abas


def _caminho_aba(z, aba):
    abas = _abas(z)
    return dict(abas)[aba] if isinstance(aba, str) else abas[aba or 0][1]


def nomes_das_abas(caminho):
    """Nomes das planilhas do arquivo sem abrir nenhuma, ou None."""
    if not isinstance(caminho, str) or not caminho.lower().endswith((".xlsx", ".xlsm")):
        return None
    try:
        with zipfile.ZipFile(caminho) as z:
            return [nome for nome, parte in _abas(z) if parte in z.namelist()] or None
    except Exception:
        return None


_LINHA = re.compile(rb'<row\b([^>]*?)(?:/>|>.*?</row>)', re.S)
_CEL_S = re.compile(rb'(<c\b[^>]*?\bt="s"[^>]*>\s*<v>)(\d+)(</v>)')
_VAZIA = b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>'


def comeco(caminho, aba, quantas):
    """Cópia do .xlsx, na memória, só com as `quantas` primeiras linhas da aba e os textos que elas usam (as outras abas ficam
    vazias). None se o arquivo não tiver a estrutura esperada."""
    if not isinstance(caminho, str) or not caminho.lower().endswith((".xlsx", ".xlsm")):
        return None
    try:
        with zipfile.ZipFile(caminho) as z:
            nomes = z.namelist()
            if "xl/workbook.xml" not in nomes or any(n.startswith("/") or "\\" in n for n in nomes):
                return None
            planilha, linhas, acabou = _caminho_aba(z, aba), [], False
            for bloco in _blocos(z, planilha, b"</row>"):
                for m in _LINHA.finditer(bloco):
                    if int(re.search(rb'\br="(\d+)"', m.group(1)).group(1)) > quantas:
                        acabou = True
                        break
                    linhas.append(m.group(0))
                if acabou:
                    break
            xml = b"".join(linhas)
            usados = {}
            novo, n = _CEL_S.subn(lambda m: m.group(1) + str(usados.setdefault(int(m.group(2)), len(usados))).encode() + m.group(3), xml)
            if n != sum(not c.endswith(b"/>") for c in re.findall(rb'<c\b[^>]*?\bt="s"[^>]*>', xml)):
                return None
            textos = [None] * len(usados)
            if usados:
                i, maior = 0, max(usados)
                for bloco in _blocos(z, "xl/sharedStrings.xml", b"</si>"):
                    for m in re.finditer(rb"<si>.*?</si>|<si/>", bloco, re.S):
                        if i in usados:
                            textos[usados[i]] = m.group(0)
                        i += 1
                    if i > maior:
                        break
                if None in textos:
                    return None
            espaco = b'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
            saida = io.BytesIO()
            with zipfile.ZipFile(saida, "w") as mini:
                for nome in nomes:
                    if nome == planilha:
                        mini.writestr(nome, b"<worksheet " + espaco + b"><sheetData>" + novo + b"</sheetData></worksheet>")
                    elif _ABA.match(nome):
                        mini.writestr(nome, _VAZIA)
                    elif nome == "xl/sharedStrings.xml":
                        mini.writestr(nome, b"<sst " + espaco + b">" + b"".join(textos) + b"</sst>")
                    elif nome in ("[Content_Types].xml", "_rels/.rels", "xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/styles.xml", "xl/theme/theme1.xml"):
                        mini.writestr(nome, z.read(nome))
        saida.seek(0)
        return saida
    except Exception:
        return None


def tres_ou_mais_colunas(caminho, aba, escolhe, linhas_cabecalho=32):
    """Linhas de dados só com as colunas escolhidas, com os mesmos valores do openpyxl (número, texto, data, verdadeiro/falso).

    `escolhe(valores)` recebe cada uma das primeiras linhas inteiras e devolve as posições das colunas quando ela for o
    cabeçalho, ou None. Devolve a lista de linhas; None quando o arquivo tem de ir pelo openpyxl."""
    try:
        from openpyxl.styles.numbers import BUILTIN_FORMATS, is_date_format
        from openpyxl.utils.datetime import from_excel
        with zipfile.ZipFile(caminho) as z:
            nomes = z.namelist()
            if "xl/workbook.xml" not in nomes or b"date1904" in z.read("xl/workbook.xml"):
                return None
            planilha = _caminho_aba(z, aba)
            datas = set()
            if "xl/styles.xml" in nomes:
                st = z.read("xl/styles.xml")
                if _DURACAO.search(st):
                    return None
                proprios = {int(re.search(rb'numFmtId="(\d+)"', m).group(1)): html.unescape(re.search(rb'formatCode="([^"]*)"', m).group(1).decode("utf-8"))
                            for m in re.findall(rb"<numFmt\b[^>]*>", st)}
                xfs = re.search(rb"<cellXfs\b.*?</cellXfs>", st, re.S)
                for i, xf in enumerate(re.findall(rb"<xf\b[^>]*>", xfs.group(0)) if xfs else []):
                    n = re.search(rb'numFmtId="(\d+)"', xf)
                    n = int(n.group(1)) if n else 0
                    if is_date_format(proprios.get(n, BUILTIN_FORMATS.get(n, "General"))):
                        datas.add(b's="%d"' % i)
            brutos = []
            if "xl/sharedStrings.xml" in nomes:
                for bloco in _blocos(z, "xl/sharedStrings.xml", b"</si>"):
                    brutos += _SI.findall(bloco)
            prontos = {}

            def valor(attrs, dentro):
                if not dentro:
                    return None
                tipo = re.search(rb'\bt="(\w+)"', attrs)
                tipo = tipo.group(1) if tipo else b"n"
                if tipo == b"inlineStr":
                    return _texto(dentro)
                v = _V.search(dentro)
                if not v or not v.group(1):
                    return None
                v = v.group(1)
                if tipo == b"s":
                    if v not in prontos:
                        prontos[v] = _texto(brutos[int(v)])
                    return prontos[v]
                if tipo == b"n":
                    n = float(v) if b"." in v or b"E" in v or b"e" in v else int(v)
                    estilo = re.search(rb'\bs="\d+"', attrs)
                    return from_excel(n) if estilo and estilo.group(0) in datas else n
                if tipo == b"b":
                    return bool(int(v))
                if tipo in (b"str", b"e"):
                    t = v.decode("utf-8")
                    return html.unescape(t) if "&" in t else t
                raise ValueError("tipo de célula não previsto")

            indice = lambda letras: sum((c - 64) * 26 ** i for i, c in enumerate(reversed(letras))) - 1  # noqa: E731
            cols, cel, cabecalho, linhas = None, None, 0, {}
            for bloco in _blocos(z, planilha, b"</row>"):
                if cols is None:                     # o cabeçalho está no primeiro pedaço
                    inicio = {}
                    for letras, numero, attrs, dentro in _CEL.findall(bloco):
                        n = int(numero)
                        if n > linhas_cabecalho:
                            break
                        inicio.setdefault(n, {})[indice(letras)] = valor(attrs, dentro)
                    for n in sorted(inicio):
                        cols = escolhe([inicio[n].get(j) for j in range(max(inicio[n]) + 1)])
                        if cols is not None:
                            cabecalho = n
                            break
                    if cols is None:
                        return None
                    por_letra = {}
                    for i, c in enumerate(cols):
                        l, n = b"", c + 1
                        while n:
                            n, r = divmod(n - 1, 26)
                            l = bytes([65 + r]) + l
                        por_letra[l] = i
                    cel = re.compile(rb'<c r="(' + b"|".join(sorted(por_letra, key=len)) + rb')(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
                for letras, numero, attrs, dentro in cel.findall(bloco):
                    v = valor(attrs, dentro)
                    if v is None:
                        continue
                    n = int(numero)
                    if n > cabecalho:
                        if n not in linhas:
                            linhas[n] = [None] * len(cols)
                        linhas[n][por_letra[letras]] = v
        return [linhas[n] for n in sorted(linhas)]
    except Exception:                                # qualquer coisa fora do previsto: o openpyxl lê ou explica o erro
        return None

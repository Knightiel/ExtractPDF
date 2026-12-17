#!/usr/bin/env python3
"""
pdf_para_excel.py - Identifica tabelas em arquivos PDF e as extrai para Excel.

Como funciona
-------------
1. Detecção (pdfplumber), em duas estratégias:
   - "linhas": tabelas com bordas/grades desenhadas (alta precisão);
   - "texto" : tabelas sem bordas, detectadas pelo alinhamento do texto;
   - "imagem": detecção visual (OpenCV) da grade desenhada na página, para PDFs
               escaneados/OCR cujas bordas são pixels e não linhas vetoriais.
               Reconhece células mescladas. O texto vem da camada de OCR do PDF
               ou, se não houver, do Tesseract (célula por célula).
2. Limpeza: remove linhas/colunas vazias, normaliza espaços e quebras de linha,
   descarta falsos positivos (ex.: parágrafos de texto).
3. Mesclagem: tabelas que continuam na página seguinte são unidas em uma só.
4. Exportação (openpyxl): uma aba por tabela + aba "Índice" com links.
   Números no formato brasileiro (1.234,56 / R$ 1.234,56 / 12,5%) viram
   números reais do Excel.

Uso rápido
----------
    pip install pdfplumber openpyxl opencv-python-headless numpy pytesseract
    python pdf_para_excel.py relatorio.pdf
    python pdf_para_excel.py relatorio.pdf -o saida.xlsx --paginas 1,3-5
    python pdf_para_excel.py pasta_com_pdfs/ -o pasta_saida/
    python pdf_para_excel.py relatorio.pdf --estrategia texto --decimal .

Uso como biblioteca
-------------------
    from pdf_para_excel import extrair_tabelas, salvar_excel
    tabelas = extrair_tabelas("relatorio.pdf")
    salvar_excel(tabelas, "saida.xlsx", origem="relatorio.pdf")

Observação: PDFs escaneados (imagens) não têm texto selecionável; para eles
é necessário aplicar OCR antes (ex.: `ocrmypdf entrada.pdf saida.pdf`).
"""
from __future__ import annotations

import argparse
import bisect
import logging
import os
import re
import sys
from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

log = logging.getLogger("pdf_para_excel")

# --------------------------------------------------------------------------- #
# Configuração das estratégias de detecção
# --------------------------------------------------------------------------- #
CONFIG_LINHAS = {
    "vertical_strategy": "lines",
    "horizontal_strategy": "lines",
    "snap_tolerance": 3,
    "join_tolerance": 3,
    "intersection_tolerance": 5,
}
CONFIG_TEXTO = {
    "vertical_strategy": "text",
    "horizontal_strategy": "text",
    "snap_tolerance": 3,
    "min_words_vertical": 3,
    "min_words_horizontal": 2,
    "text_x_tolerance": 2,
}

FONTE = "Arial"


# --------------------------------------------------------------------------- #
# Modelo de dados
# --------------------------------------------------------------------------- #
@dataclass
class Tabela:
    paginas: list[int]      # páginas (1-based) que a tabela ocupa
    indice: int             # ordem da tabela na página inicial
    metodo: str             # "linhas" ou "texto"
    linhas: list[list[str]] # todas as linhas (inclusive cabeçalho, se houver)
    topo: float             # posição vertical do topo na primeira página
    base: float             # posição vertical da base na última página
    altura_pagina: float

    @property
    def n_colunas(self) -> int:
        return len(self.linhas[0]) if self.linhas else 0


# --------------------------------------------------------------------------- #
# Limpeza e validação
# --------------------------------------------------------------------------- #
def _limpar_celula(valor) -> str:
    if valor is None:
        return ""
    return re.sub(r"\s+", " ", str(valor)).strip()


def limpar_linhas(bruto: list[list]) -> list[list[str]]:
    """Normaliza células e remove linhas e colunas totalmente vazias."""
    linhas = [[_limpar_celula(c) for c in linha] for linha in bruto]
    linhas = [l for l in linhas if any(l)]
    if not linhas:
        return []
    largura = max(len(l) for l in linhas)
    linhas = [l + [""] * (largura - len(l)) for l in linhas]
    manter = [j for j in range(largura) if any(l[j] for l in linhas)]
    return [[l[j] for j in manter] for l in linhas]


def aparar_texto(linhas: list[list[str]]) -> list[list[str]]:
    """
    Para tabelas sem bordas: remove do topo/rodapé as linhas cujo padrão de colunas
    preenchidas não combina com o padrão dominante (ex.: parágrafos vizinhos).
    Retorna [] se não houver um padrão repetido o bastante (provável texto corrido).
    """
    if not linhas:
        return []
    padroes = [frozenset(j for j, c in enumerate(l) if c) for l in linhas]
    dominante, qtd = Counter(padroes).most_common(1)[0]
    if qtd < max(3, 0.5 * len(linhas)):
        return []
    ini, fim = 0, len(linhas)
    while ini < fim and not padroes[ini] <= dominante:
        ini += 1
    while fim > ini and not padroes[fim - 1] <= dominante:
        fim -= 1
    return limpar_linhas(linhas[ini:fim])


def tabela_valida(linhas: list[list[str]], metodo: str) -> bool:
    """Filtra falsos positivos (parágrafos, rodapés, colunas fantasmas...)."""
    if len(linhas) < 2 or len(linhas[0]) < 2:
        return False
    total = len(linhas) * len(linhas[0])
    preenchidas = [c for l in linhas for c in l if c]
    if not preenchidas:
        return False
    if len(preenchidas) / total < (0.35 if metodo == "linhas" else 0.6):
        return False
    if metodo == "texto":
        if len(linhas) < 3:
            return False
        if sum(len(c) for c in preenchidas) / len(preenchidas) > 50:
            return False  # células longas demais = provavelmente texto corrido
    return True


# --------------------------------------------------------------------------- #
# Detecção
# --------------------------------------------------------------------------- #
def _tem_numeros(linhas: list[list[str]]) -> bool:
    """Pelo menos 20% das células do corpo são numéricas (evita texto corrido)."""
    corpo = [c for l in linhas[1:] for c in l if c and not re.fullmatch(r"[-–—_.\s]+", c)]
    if not corpo:
        return False
    num = sum(1 for c in corpo if converter_numero(c, ",") or converter_numero(c, "."))
    return num / len(corpo) >= 0.2


def _detectar(pagina, config: dict, metodo: str, exigir_numeros: bool = False):
    achadas = []
    for t in pagina.find_tables(config):
        linhas = limpar_linhas(t.extract())
        if metodo == "texto":
            linhas = aparar_texto(linhas)
        if tabela_valida(linhas, metodo) and (not exigir_numeros or _tem_numeros(linhas)):
            achadas.append((t.bbox, linhas))
    achadas.sort(key=lambda x: x[0][1])  # ordena de cima para baixo
    return achadas


def _sem_regioes(pagina, regioes):
    """Devolve a página sem os objetos que estão dentro das regiões dadas."""
    def fora(obj):
        cx, cy = (obj["x0"] + obj["x1"]) / 2, (obj["top"] + obj["bottom"]) / 2
        return not any(x0 <= cx <= x1 and t <= cy <= b for x0, t, x1, b in regioes)
    return pagina.filter(fora)


# --------------------------------------------------------------------------- #
# Detecção visual (PDFs escaneados / bordas em pixels)
# --------------------------------------------------------------------------- #
DPI_VISAO = 200
_avisos_emitidos: set[str] = set()


def _avisar_uma_vez(chave: str, msg: str) -> None:
    if chave not in _avisos_emitidos:
        _avisos_emitidos.add(chave)
        log.warning(msg)


def _visao():
    try:
        import cv2
        import numpy as np
        return cv2, np
    except ImportError:
        return None, None


def _carregar_ocr():
    """Carrega o pytesseract (opcional) e localiza o executável do Tesseract."""
    try:
        import pytesseract
    except ImportError:
        return None
    cmd = os.environ.get("TESSERACT_CMD")
    if not cmd and os.name == "nt":
        for cand in (r"C:\Program Files\Tesseract-OCR\tesseract.exe",
                     r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"):
            if os.path.exists(cand):
                cmd = cand
                break
    if cmd:
        pytesseract.pytesseract.tesseract_cmd = cmd
    return pytesseract


def _sem_marca_dagua(pagina):
    """Remove texto inclinado (marcas d'água) se ele for minoria na página."""
    chars = pagina.chars
    if not chars:
        return pagina
    giradas = sum(1 for c in chars if not c.get("upright", True))
    if 0 < giradas <= 0.3 * len(chars):
        return pagina.filter(lambda o: o.get("object_type") != "char" or o.get("upright", True))
    return pagina


def _pagina_e_imagem(pagina) -> bool:
    """A página é essencialmente uma imagem (digitalização)? Imagens cobrem >= 50% da área."""
    area_pagina = float(pagina.width * pagina.height)
    if area_pagina <= 0:
        return False
    coberta = 0.0
    for im in pagina.images:
        w = max(0.0, min(im["x1"], pagina.width) - max(im["x0"], 0))
        h = max(0.0, min(im["bottom"], pagina.height) - max(im["top"], 0))
        coberta += w * h
    return coberta / area_pagina >= 0.5


def _agrupar(indices, folga: int = 4) -> list[int]:
    """Agrupa posições vizinhas (linhas grossas) e devolve o centro de cada grupo."""
    grupos: list[list[int]] = []
    for i in indices:
        if grupos and i - grupos[-1][-1] <= folga:
            grupos[-1].append(int(i))
        else:
            grupos.append([int(i)])
    return [sum(g) // len(g) for g in grupos]


def _linha_presente(mascara, vertical: bool, pos: int, ini: int, fim: int) -> bool:
    """Há traço de linha em `pos` ao longo do trecho [ini, fim]?"""
    if fim - ini < 8:
        return True
    if vertical:
        faixa = mascara[ini + 2:fim - 1, max(pos - 3, 0):pos + 4]
        return bool((faixa.max(axis=1) > 0).mean() >= 0.5)
    faixa = mascara[max(pos - 3, 0):pos + 4, ini + 2:fim - 1]
    return bool((faixa.max(axis=0) > 0).mean() >= 0.5)


def _texto_das_palavras(palavras: list[dict]) -> str:
    palavras = sorted(palavras, key=lambda w: w["cy"])
    linhas: list[list[dict]] = []
    for w in palavras:
        if linhas and abs(w["cy"] - linhas[-1][0]["cy"]) <= 0.6 * w["h"]:
            linhas[-1].append(w)
        else:
            linhas.append([w])
    return " ".join(" ".join(x["t"] for x in sorted(l, key=lambda x: x["cx"])) for l in linhas)


def _ocr_celula(cinza, caixa, ocr, idioma: str) -> str:
    """Lê uma célula com o Tesseract. caixa = (x0, y0, x1, y1) em pixels."""
    cv2, np = _visao()
    x0, y0, x1, y1 = caixa
    recorte = cinza[y0 + 3:y1 - 2, x0 + 3:x1 - 2]
    if recorte.size == 0 or (recorte < 128).mean() < 0.002:
        return ""  # célula em branco
    recorte = cv2.resize(recorte, None, fx=2, fy=2, interpolation=cv2.INTER_CUBIC)
    # Otsu: mantém o texto escuro e apaga marca d'água/ruído claro
    _, recorte = cv2.threshold(recorte, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    recorte = cv2.copyMakeBorder(recorte, 12, 12, 12, 12, cv2.BORDER_CONSTANT, value=255)
    try:
        for psm in (6, 7, 8):  # bloco, linha única, palavra única
            texto = ocr.image_to_string(recorte, lang=idioma, config=f"--psm {psm}").strip()
            if texto:
                return texto
        return ""
    except Exception as e:  # idioma ausente, binário não encontrado...
        if idioma != "eng":
            _avisar_uma_vez("ocr-idioma", f"OCR no idioma '{idioma}' falhou ({e}); usando 'eng'.")
            return _ocr_celula(cinza, caixa, ocr, "eng")
        _avisar_uma_vez("ocr-falha", f"Tesseract não pôde ser executado: {e}")
        return ""


def _detectar_imagem(pagina, idioma_ocr: str = "por+eng"):
    """
    Detecta tabelas desenhadas (com grade) na imagem da página.
    Retorna lista de (bbox_em_pontos, matriz_de_texto).
    """
    cv2, np = _visao()
    if cv2 is None:
        _avisar_uma_vez("sem-cv", "Detecção visual desativada: instale com "
                        "'pip install opencv-python-headless numpy'.")
        return []

    dpi = DPI_VISAO
    escala = dpi / 72
    img = pagina.to_image(resolution=dpi).original.convert("RGB")
    cinza = cv2.cvtColor(np.array(img), cv2.COLOR_RGB2GRAY)

    # 1) máscaras de linhas horizontais e verticais
    bw = cv2.adaptiveThreshold(cinza, 255, cv2.ADAPTIVE_THRESH_MEAN_C,
                               cv2.THRESH_BINARY_INV, 15, 10)
    k3 = np.ones((3, 3), np.uint8)
    horiz = cv2.dilate(cv2.morphologyEx(
        bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (int(dpi * 0.5), 1))), k3)
    vert = cv2.dilate(cv2.morphologyEx(
        bw, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (1, int(dpi * 0.12)))), k3)

    # 2) regiões que contêm grades
    ligado = cv2.dilate(cv2.bitwise_or(horiz, vert), np.ones((9, 9), np.uint8))
    contornos, _ = cv2.findContours(ligado, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    # 3) texto: camada de texto do PDF (sem marca d'água) ou OCR por célula
    tem_texto = len(pagina.chars) > 0
    palavras: list[dict] = []
    if tem_texto:
        for w in _sem_marca_dagua(pagina).extract_words(x_tolerance=2, y_tolerance=2):
            palavras.append({
                "t": w["text"], "h": (w["bottom"] - w["top"]) * escala,
                "cx": (w["x0"] + w["x1"]) / 2 * escala, "cy": (w["top"] + w["bottom"]) / 2 * escala,
            })
    ocr = None if tem_texto else _carregar_ocr()

    resultado = []
    for cnt in sorted(contornos, key=lambda c: cv2.boundingRect(c)[1]):
        x, y, w, h = cv2.boundingRect(cnt)
        if w < dpi * 1.0 or h < dpi * 0.25:
            continue

        # posições das linhas dentro da região
        perfil_h = (horiz[y:y + h, x:x + w] > 0).sum(axis=1)
        perfil_v = (vert[y:y + h, x:x + w] > 0).sum(axis=0)
        ys = [y + v for v in _agrupar(np.where(perfil_h >= 0.25 * w)[0])]
        xs = [x + v for v in _agrupar(np.where(perfil_v >= 0.25 * h)[0])]
        if len(ys) < 3 or len(xs) < 3:
            continue
        nl, nc = len(ys) - 1, len(xs) - 1

        # células mescladas = ausência de linha divisória entre vizinhas
        pai = list(range(nl * nc))

        def achar(a):
            while pai[a] != a:
                pai[a] = pai[pai[a]]
                a = pai[a]
            return a

        for r in range(nl):
            for c in range(nc):
                a = r * nc + c
                if c + 1 < nc and not _linha_presente(vert, True, xs[c + 1], ys[r], ys[r + 1]):
                    pai[achar(a)] = achar(a + 1)
                if r + 1 < nl and not _linha_presente(horiz, False, ys[r + 1], xs[c], xs[c + 1]):
                    pai[achar(a)] = achar(a + nc)

        grupos: dict[int, list[tuple[int, int]]] = defaultdict(list)
        for r in range(nl):
            for c in range(nc):
                grupos[achar(r * nc + c)].append((r, c))

        # palavras da camada de texto -> grupo da célula onde caem
        por_grupo: dict[int, list[dict]] = defaultdict(list)
        if tem_texto:
            for p in palavras:
                r = bisect.bisect_right(ys, p["cy"]) - 1
                c = bisect.bisect_right(xs, p["cx"]) - 1
                if 0 <= r < nl and 0 <= c < nc:
                    por_grupo[achar(r * nc + c)].append(p)

        matriz = [[""] * nc for _ in range(nl)]
        for raiz, cels in grupos.items():
            r0, c0 = min(r for r, _ in cels), min(c for _, c in cels)
            if tem_texto:
                texto = _texto_das_palavras(por_grupo.get(raiz, []))
            elif ocr is not None:
                r1, c1 = max(r for r, _ in cels), max(c for _, c in cels)
                texto = _ocr_celula(cinza, (xs[c0], ys[r0], xs[c1 + 1], ys[r1 + 1]), ocr, idioma_ocr)
            else:
                texto = ""
            matriz[r0][c0] = texto

        linhas = limpar_linhas(matriz)
        if not linhas:
            if not tem_texto and ocr is None:
                _avisar_uma_vez(
                    "sem-ocr", "Tabela detectada na imagem, mas a página não tem texto e o OCR não "
                    "está disponível. Instale o Tesseract e 'pip install pytesseract' "
                    "(ou aplique ocrmypdf no PDF).")
            continue
        if tabela_valida(linhas, "imagem"):
            bbox = (xs[0] / escala, ys[0] / escala, xs[-1] / escala, ys[-1] / escala)
            resultado.append((bbox, linhas))
    return resultado


def _salvar_debug(pagina, achadas, destino: Path) -> None:
    """Salva a imagem da página com as tabelas detectadas marcadas."""
    from PIL import ImageDraw
    esc = 100 / 72
    img = pagina.to_image(resolution=100).original.convert("RGB")
    d = ImageDraw.Draw(img)
    cores = {"linhas": "red", "texto": "blue", "imagem": "green"}
    for k, (b, _, m) in enumerate(achadas, start=1):
        caixa = [v * esc for v in b]
        d.rectangle(caixa, outline=cores.get(m, "red"), width=3)
        d.text((caixa[0] + 4, caixa[1] + 4), f"T{k} [{m}]", fill=cores.get(m, "red"))
    destino.parent.mkdir(parents=True, exist_ok=True)
    img.save(destino)


def _pode_mesclar(anterior: Tabela, atual: Tabela) -> bool:
    """A tabela atual é continuação da anterior (quebra de página)?"""
    return (
        anterior.paginas[-1] == atual.paginas[0] - 1
        and anterior.metodo == atual.metodo
        and anterior.n_colunas == atual.n_colunas
        and anterior.base > 0.65 * anterior.altura_pagina
        and atual.topo < 0.35 * atual.altura_pagina
    )


def extrair_tabelas(
    caminho_pdf: str | Path,
    paginas: list[int] | None = None,
    estrategia: str = "auto",
    mesclar: bool = True,
    pasta_debug: str | Path | None = None,
    idioma_ocr: str = "por+eng",
) -> list[Tabela]:
    """
    Extrai todas as tabelas de um PDF.

    paginas     : lista de páginas (1-based); None = todas.
    estrategia  : "auto" (linhas -> texto -> imagem, nessa ordem), "linhas", "texto" ou "imagem".
    mesclar     : une tabelas que continuam na página seguinte.
    pasta_debug : se informada, salva PNGs mostrando o que foi detectado em cada página.
    idioma_ocr  : idioma(s) do Tesseract usado quando a página não tem texto.
    """
    tabelas: list[Tabela] = []
    caminho_pdf = Path(caminho_pdf)
    with pdfplumber.open(str(caminho_pdf)) as pdf:
        total = len(pdf.pages)
        alvo = paginas or list(range(1, total + 1))
        alvo = [p for p in alvo if 1 <= p <= total]

        for num in alvo:
            original = pdf.pages[num - 1]
            pagina = _sem_marca_dagua(original)  # ignora marcas d'água inclinadas

            achadas = []  # (bbox, linhas, metodo)
            # Página escaneada: a grade visual é mais confiável que linhas vetoriais/texto
            imagem_primeiro = estrategia == "imagem" or (
                estrategia == "auto" and _pagina_e_imagem(original))
            if imagem_primeiro:
                achadas += [(b, l, "imagem") for b, l in _detectar_imagem(original, idioma_ocr)]
            if not achadas and estrategia in ("auto", "linhas"):
                achadas += [(b, l, "linhas") for b, l in _detectar(pagina, CONFIG_LINHAS, "linhas")]
            if estrategia in ("auto", "texto"):
                # Procura tabelas sem bordas apenas FORA das regiões já detectadas
                ocupadas = [b for b, _, _ in achadas]
                alvo_texto = _sem_regioes(pagina, ocupadas) if ocupadas else pagina
                achadas += [(b, l, "texto") for b, l in
                            _detectar(alvo_texto, CONFIG_TEXTO, "texto",
                                      exigir_numeros=(estrategia == "auto"))]
            if not achadas and estrategia == "auto" and not imagem_primeiro:
                achadas += [(b, l, "imagem") for b, l in _detectar_imagem(original, idioma_ocr)]
            achadas.sort(key=lambda x: x[0][1])  # de cima para baixo
            rotulo = "/".join(sorted({m for _, _, m in achadas})) or "-"

            log.info("Página %d/%d: %d tabela(s) [%s]", num, total, len(achadas), rotulo)
            if pasta_debug:
                _salvar_debug(original, achadas, Path(pasta_debug) / f"{caminho_pdf.stem}_p{num}.png")

            for i, (bbox, linhas, metodo) in enumerate(achadas, start=1):
                nova = Tabela(
                    paginas=[num], indice=i, metodo=metodo, linhas=linhas,
                    topo=bbox[1], base=bbox[3], altura_pagina=float(original.height),
                )
                if mesclar and i == 1 and tabelas and _pode_mesclar(tabelas[-1], nova):
                    ant = tabelas[-1]
                    novas = nova.linhas
                    if novas and novas[0] == ant.linhas[0]:
                        novas = novas[1:]  # cabeçalho repetido na nova página
                    ant.linhas.extend(novas)
                    ant.paginas.append(num)
                    ant.base = nova.base
                    log.info("  ↳ continuação da tabela da página %d (mesclada)", ant.paginas[0])
                else:
                    tabelas.append(nova)

        if not tabelas and alvo and not any(pdf.pages[n - 1].chars for n in alvo):
            log.warning(
                "O PDF não tem texto selecionável (escaneado). Para melhores resultados, instale o "
                "Tesseract + 'pip install pytesseract opencv-python-headless numpy' "
                "ou aplique OCR antes (ocrmypdf)."
            )
    return tabelas


# --------------------------------------------------------------------------- #
# Conversão de números (formato BR ou US)
# --------------------------------------------------------------------------- #
_MOEDA = re.compile(r"(R\$|US\$|\$|€|£)")


def converter_numero(texto: str, decimal: str = ","):
    """
    Converte texto em número. Retorna (valor, formato_excel) ou None.
    Aceita: 1.234,56 | R$ 1.234,56 | (1.234,56) | -12,5 | 45% | 1234
    Mantém como texto: códigos com zero à esquerda (00123), datas, CPF/CNPJ etc.
    """
    s = texto.strip()
    if not s:
        return None
    s = _MOEDA.sub("", s).strip()
    mais_menos = s.startswith("±")
    if mais_menos or s.startswith("+"):
        s = s[1:].strip()
    negativo = False
    if s.startswith("(") and s.endswith(")"):
        negativo, s = True, s[1:-1].strip()
    if s.startswith("-"):
        negativo, s = True, s[1:].strip()
    percentual = s.endswith("%")
    if percentual:
        s = s[:-1].strip()
    if not re.fullmatch(r"\d[\d.,]*", s):
        return None

    milhar = "." if decimal == "," else ","
    if decimal in s:
        if s.count(decimal) > 1:
            return None
        inteiro, frac = s.split(decimal)
    else:
        inteiro, frac = s, ""
    if milhar in inteiro:
        if not re.fullmatch(r"\d{1,3}(?:" + re.escape(milhar) + r"\d{3})+", inteiro):
            return None  # ex.: 1.2.3 não é número
        inteiro = inteiro.replace(milhar, "")
    if not inteiro.isdigit() or (frac and not frac.isdigit()):
        return None
    if len(inteiro) > 1 and inteiro.startswith("0") and not frac and not percentual:
        return None  # código com zero à esquerda

    valor = float(f"{inteiro}.{frac}") if frac else int(inteiro)
    if negativo:
        valor = -valor
    if percentual:
        fmt = "0.00%" if frac else "0%"
        valor = valor / 100
    elif frac:
        fmt = "#,##0." + "0" * len(frac)
    else:
        fmt = "#,##0"
    if mais_menos:
        fmt = '"±"' + fmt
    return valor, fmt


def detectar_decimal(linhas: list[list[str]]) -> str:
    """Decide se a tabela usa vírgula ou ponto como separador decimal."""
    votos = {",": 0, ".": 0}
    for l in linhas:
        for c in l:
            v, p = converter_numero(c, ","), converter_numero(c, ".")
            if v is not None and p is None:
                votos[","] += 1
            elif p is not None and v is None:
                votos["."] += 1
    return "." if votos["."] > votos[","] else ","


# --------------------------------------------------------------------------- #
# Exportação para Excel
# --------------------------------------------------------------------------- #
_BORDA = Border(*(Side(style="thin", color="BFBFBF"),) * 4)
_FILL_CAB = PatternFill("solid", start_color="1F4E78")
_FONTE_CAB = Font(name=FONTE, size=10, bold=True, color="FFFFFF")
_FONTE_CORPO = Font(name=FONTE, size=10)
_FONTE_LINK = Font(name=FONTE, size=10, color="0563C1", underline="single")


def _nome_aba(tabela: Tabela, usados: set[str]) -> str:
    p = tabela.paginas
    rotulo = f"{p[0]}" if len(p) == 1 else f"{p[0]}-{p[-1]}"
    base = f"P{rotulo}_T{tabela.indice}"
    nome, n = base, 2
    while nome in usados:
        nome, n = f"{base}_{n}", n + 1
    usados.add(nome)
    return nome


def _tem_cabecalho(linhas: list[list[str]], decimal: str) -> bool:
    primeira = [c for c in linhas[0] if c]
    return bool(primeira) and all(converter_numero(c, decimal) is None for c in primeira)


def salvar_excel(
    tabelas: list[Tabela],
    destino: str | Path,
    origem: str = "",
    converter_numeros: bool = True,
    decimal: str = "auto",
) -> Path:
    """Grava as tabelas em um .xlsx (aba 'Índice' + uma aba por tabela)."""
    wb = Workbook()
    indice = wb.active
    indice.title = "Índice"
    indice.append(["Aba", "Arquivo de origem", "Páginas", "Linhas de dados", "Colunas", "Método"])

    usados: set[str] = {"Índice"}
    for tab in tabelas:
        nome = _nome_aba(tab, usados)
        ws = wb.create_sheet(nome)

        linhas = [l[:] for l in tab.linhas]
        dec = detectar_decimal(linhas) if decimal == "auto" else decimal
        if _tem_cabecalho(linhas, dec):
            cabecalho = linhas.pop(0)
        else:
            cabecalho = [f"Coluna {i}" for i in range(1, tab.n_colunas + 1)]

        # cabeçalho
        ws.append(cabecalho)
        for c in ws[1]:
            c.font, c.fill, c.border = _FONTE_CAB, _FILL_CAB, _BORDA
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        # corpo
        for linha in linhas:
            ws.append([None] * len(linha))
            r = ws.max_row
            for j, texto in enumerate(linha, start=1):
                cel = ws.cell(row=r, column=j)
                num = converter_numero(texto, dec) if converter_numeros else None
                if num is not None:
                    cel.value, cel.number_format = num
                    cel.alignment = Alignment(horizontal="right", vertical="top")
                else:
                    cel.value = texto or None
                    cel.alignment = Alignment(vertical="top", wrap_text=True)
                cel.font, cel.border = _FONTE_CORPO, _BORDA

        # largura das colunas, painel congelado e filtro
        for j in range(1, tab.n_colunas + 1):
            maior = max(
                (len(str(ws.cell(row=r, column=j).value or "")) for r in range(1, ws.max_row + 1)),
                default=8,
            )
            ws.column_dimensions[get_column_letter(j)].width = min(max(maior + 2, 10), 50)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        # índice
        pags = (str(tab.paginas[0]) if len(tab.paginas) == 1
                else f"{tab.paginas[0]}–{tab.paginas[-1]}")
        indice.append([nome, Path(origem).name if origem else "", pags,
                       len(linhas), tab.n_colunas, tab.metodo])
        link = indice.cell(row=indice.max_row, column=1)
        link.hyperlink = f"#'{nome}'!A1"
        link.font = _FONTE_LINK

    # formatação da aba Índice
    for c in indice[1]:
        c.font, c.fill, c.border = _FONTE_CAB, _FILL_CAB, _BORDA
        c.alignment = Alignment(horizontal="center")
    for linha in indice.iter_rows(min_row=2):
        for c in linha:
            c.border = _BORDA
            if c.column > 1:
                c.font = _FONTE_CORPO
    for col, larg in zip("ABCDEF", (16, 34, 10, 16, 10, 10)):
        indice.column_dimensions[col].width = larg
    indice.freeze_panes = "A2"

    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    wb.save(destino)
    return destino


# --------------------------------------------------------------------------- #
# Linha de comando
# --------------------------------------------------------------------------- #
def interpretar_paginas(spec: str | None) -> list[int] | None:
    """'1,3-5' -> [1, 3, 4, 5]"""
    if not spec:
        return None
    saida: list[int] = []
    for parte in spec.split(","):
        parte = parte.strip()
        if "-" in parte:
            a, b = parte.split("-", 1)
            saida.extend(range(int(a), int(b) + 1))
        elif parte:
            saida.append(int(parte))
    return sorted(set(saida))


def processar(pdf: Path, destino: Path, args) -> bool:
    tabelas = extrair_tabelas(
        pdf,
        paginas=interpretar_paginas(args.paginas),
        estrategia=args.estrategia,
        mesclar=not args.sem_mesclar,
        pasta_debug=(Path(args.debug) if args.debug else None),
        idioma_ocr=args.ocr_idioma,
    )
    if not tabelas:
        log.warning("%s: nenhuma tabela encontrada.", pdf.name)
        return False
    saida = salvar_excel(
        tabelas, destino, origem=str(pdf),
        converter_numeros=not args.manter_texto, decimal=args.decimal,
    )
    print(f"{pdf.name}: {len(tabelas)} tabela(s) -> {saida}")
    return True


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(
        description="Extrai tabelas de PDFs para Excel (.xlsx).",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    ap.add_argument("entrada", type=Path, help="arquivo PDF ou pasta com PDFs")
    ap.add_argument("-o", "--saida", type=Path,
                    help="arquivo .xlsx (um PDF) ou pasta de destino (vários PDFs)")
    ap.add_argument("-p", "--paginas", help="páginas a processar, ex.: 1,3-5 (padrão: todas)")
    ap.add_argument("-e", "--estrategia", choices=["auto", "linhas", "texto", "imagem"], default="auto",
                    help="auto = linhas, depois texto, depois imagem (para PDFs escaneados)")
    ap.add_argument("--decimal", choices=["auto", ",", "."], default="auto",
                    help="separador decimal dos números no PDF (auto = detecta por tabela)")
    ap.add_argument("--ocr-idioma", default="por+eng",
                    help="idioma(s) do Tesseract para páginas sem texto")
    ap.add_argument("--debug", metavar="PASTA",
                    help="salva imagens das páginas com as tabelas detectadas marcadas")
    ap.add_argument("--manter-texto", action="store_true",
                    help="não converter números (tudo fica como texto)")
    ap.add_argument("--sem-mesclar", action="store_true",
                    help="não unir tabelas que continuam na página seguinte")
    ap.add_argument("-v", "--verbose", action="store_true", help="mostra detalhes por página")
    args = ap.parse_args(argv)

    logging.basicConfig(level=logging.INFO if args.verbose else logging.WARNING,
                        format="%(message)s")

    if not args.entrada.exists():
        ap.error(f"não encontrado: {args.entrada}")

    if args.entrada.is_dir():
        pdfs = sorted(args.entrada.glob("*.pdf"))
        if not pdfs:
            ap.error("nenhum PDF na pasta informada")
        pasta = args.saida or args.entrada
        ok = [processar(p, pasta / f"{p.stem}.xlsx", args) for p in pdfs]
        return 0 if any(ok) else 1

    destino = args.saida or args.entrada.with_suffix(".xlsx")
    return 0 if processar(args.entrada, destino, args) else 1


if __name__ == "__main__":
    sys.exit(main())
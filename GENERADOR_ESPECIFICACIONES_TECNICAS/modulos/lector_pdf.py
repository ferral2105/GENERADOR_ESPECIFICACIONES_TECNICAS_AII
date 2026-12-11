"""Módulo para la lectura de presupuestos en PDF digital y PDF escaneado (con OCR)."""

from __future__ import annotations

import json
import re
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pdfplumber
import pypdfium2 as pdfium
from PIL import Image

from .identificador_partidas import (
    FilaCruda,
    ResultadoPresupuesto,
    clasificar_filas_presupuesto,
    es_codigo_jerarquico,
    es_fila_total_o_recurso,
    es_unidad_valida,
)
from .lector_excel import (
    COLS_CODIGO,
    COLS_DESCRIPCION,
    COLS_METRADO,
    COLS_PARCIAL,
    COLS_PU,
    COLS_UNIDAD,
)
from .lector_word import normalizar_basico


def _es_encabezado_tabla_pdf(fila_celdas: List[str]) -> Optional[Dict[str, int]]:
    """Detecta si una fila de tabla PDF corresponde al encabezado del presupuesto."""
    mapeo: Dict[str, int] = {}
    for c_idx, raw in enumerate(fila_celdas):
        t = normalizar_basico(raw)
        if not t:
            continue
        if "codigo" not in mapeo and (t in COLS_CODIGO or t.startswith("ITEM")):
            mapeo["codigo"] = c_idx
        elif "descripcion" not in mapeo and (t in COLS_DESCRIPCION or "DESCRIPCION" in t):
            mapeo["descripcion"] = c_idx
        elif "unidad" not in mapeo and (t in COLS_UNIDAD or t.startswith("UNID")):
            mapeo["unidad"] = c_idx
        elif "metrado" not in mapeo and (t in COLS_METRADO or "METRADO" in t):
            mapeo["metrado"] = c_idx
        elif "pu" not in mapeo and (t in COLS_PU or "PRECIO" in t):
            mapeo["pu"] = c_idx
        elif "parcial" not in mapeo and (t in COLS_PARCIAL or "PARCIAL" in t):
            mapeo["parcial"] = c_idx

    if "descripcion" in mapeo and ("codigo" in mapeo or "unidad" in mapeo):
        if "codigo" not in mapeo and mapeo["descripcion"] > 0:
            mapeo["codigo"] = mapeo["descripcion"] - 1
        return mapeo
    return None


def _parsear_linea_texto_presupuesto(linea: str) -> Optional[Tuple[str, FilaCruda]]:
    """Intenta parsear una línea de texto de presupuesto (digital u OCR).

    Retorna ("FILA", FilaCruda) si inicia con código jerárquico,
    ("CONTINUACION", FilaCruda) si parece continuación de descripción, o None.
    """
    txt = re.sub(r"\s+", " ", linea).strip()
    if not txt:
        return None

    # Caso 1: Inicia con código jerárquico: 01, 01.01, 01.01.02, etc.
    m_cod = re.match(r"^(\d{1,3}(?:\.\d{1,3})*\.?)\s+(.+)$", txt)
    if m_cod and es_codigo_jerarquico(m_cod.group(1)):
        cod = m_cod.group(1).strip()
        resto = m_cod.group(2).strip()

        # Quitar posibles números al final (metrado, PU, parcial) para aislar unidad y descripción
        # Patrón típico: DESCRIPCION  UND  12.00  150.00  1,800.00
        tokens = resto.split(" ")
        # Buscar desde el final hacia atrás la unidad después de quitar montos numéricos
        idx = len(tokens) - 1
        nums_cola: List[str] = []
        while idx >= 0 and re.match(r"^[\d,]+(?:\.\d+)?$", tokens[idx]):
            nums_cola.insert(0, tokens[idx])
            idx -= 1

        unidad = ""
        if idx >= 0 and es_unidad_valida(tokens[idx]):
            unidad = tokens[idx]
            desc = " ".join(tokens[:idx]).strip()
        else:
            # A veces la unidad está antes de los números o no hay números (título/subtítulo)
            # Revisar si hay unidad en los últimos 2 tokens no numéricos
            desc = " ".join(tokens[: idx + 1]).strip() if nums_cola else resto

        metrado = nums_cola[0] if len(nums_cola) >= 1 else ""
        pu = nums_cola[1] if len(nums_cola) >= 2 else ""
        parcial = nums_cola[2] if len(nums_cola) >= 3 else ""

        return (
            "FILA",
            FilaCruda(
                codigo=cod,
                descripcion=desc,
                unidad=unidad,
                metrado=metrado,
                precio_unitario=pu,
                parcial=parcial,
                linea_completa=txt,
            ),
        )

    return ("CONTINUACION", FilaCruda(descripcion=txt, linea_completa=txt))


def _extraer_de_tablas_pdf(tablas: List[List[List[Optional[str]]]], etiqueta_pag: str) -> List[FilaCruda]:
    """Extrae filas crudas desde tablas detectadas por pdfplumber."""
    filas: List[FilaCruda] = []
    cols_activas: Optional[Dict[str, int]] = None

    for tabla in tablas:
        for row in tabla:
            celdas = [re.sub(r"\s+", " ", str(c or "")).strip() for c in row]
            if not any(celdas):
                continue

            hdr = _es_encabezado_tabla_pdf(celdas)
            if hdr is not None:
                cols_activas = hdr
                continue

            if cols_activas is not None:
                def _get(k: str) -> str:
                    c = cols_activas.get(k)
                    return celdas[c] if c is not None and c < len(celdas) else ""

                cod = _get("codigo")
                desc = _get("descripcion")
                und = _get("unidad")
                met = _get("metrado")
                pu = _get("pu")
                par = _get("parcial")

                # Manejo de líneas envueltas sin código ni unidad
                if not cod and not und and desc and filas:
                    if not es_fila_total_o_recurso("", desc, ""):
                        filas[-1].descripcion = f"{filas[-1].descripcion} {desc}".strip()
                    continue

                if cod or desc:
                    filas.append(
                        FilaCruda(
                            codigo=cod,
                            descripcion=desc,
                            unidad=und,
                            metrado=met,
                            precio_unitario=pu,
                            parcial=par,
                            origen=etiqueta_pag,
                        )
                    )
            else:
                # Tabla sin encabezado repetido en esta página: intentar heurística por celdas
                linea = " ".join(c for c in celdas if c)
                res = _parsear_linea_texto_presupuesto(linea)
                if res:
                    tipo, f = res
                    f.origen = etiqueta_pag
                    if tipo == "FILA":
                        filas.append(f)
                    elif tipo == "CONTINUACION" and filas and not es_fila_total_o_recurso("", f.descripcion, ""):
                        filas[-1].descripcion = f"{filas[-1].descripcion} {f.descripcion}".strip()
    return filas


def _extraer_de_palabras_pdf(words: List[Dict[str, Any]], etiqueta_pag: str) -> List[FilaCruda]:
    """Agrupa palabras por coordenada Y y reconstruye líneas para PDFs sin bordes de tabla."""
    if not words:
        return []
    words_sorted = sorted(words, key=lambda w: (round(w["top"] / 4) * 4, w["x0"]))
    lineas: List[List[Dict[str, Any]]] = []
    linea_actual: List[Dict[str, Any]] = []
    y_ref: Optional[float] = None

    for w in words_sorted:
        if y_ref is None or abs(w["top"] - y_ref) <= 5.0:
            linea_actual.append(w)
            if y_ref is None:
                y_ref = w["top"]
        else:
            lineas.append(sorted(linea_actual, key=lambda x: x["x0"]))
            linea_actual = [w]
            y_ref = w["top"]
    if linea_actual:
        lineas.append(sorted(linea_actual, key=lambda x: x["x0"]))

    filas: List[FilaCruda] = []
    for ln in lineas:
        texto_ln = " ".join(w["text"] for w in ln)
        res = _parsear_linea_texto_presupuesto(texto_ln)
        if not res:
            continue
        tipo, f = res
        f.origen = etiqueta_pag
        if tipo == "FILA":
            filas.append(f)
        elif tipo == "CONTINUACION" and filas and not es_fila_total_o_recurso("", f.descripcion, ""):
            # Evitar unir encabezados o notas largas al último ítem
            if len(f.descripcion) < 90 and not any(k in normalizar_basico(f.descripcion) for k in ("PAGINA", "PRESUPUESTO", "PROYECTO", "FECHA")):
                filas[-1].descripcion = f"{filas[-1].descripcion} {f.descripcion}".strip()
    return filas


def _ejecutar_ocr_windows(rutas_imagenes: List[Path]) -> Dict[str, List[Dict[str, Any]]]:
    """Ejecuta Windows.Media.Ocr sobre una lista de imágenes PNG y retorna palabras con coordenadas."""
    if not rutas_imagenes:
        return {}

    with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False, encoding="utf-8") as tf_out:
        out_json_path = Path(tf_out.name)

    lista_json = json.dumps([str(p) for p in rutas_imagenes])
    ps_script = f"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
Add-Type -AssemblyName System.Runtime.WindowsRuntime
[Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.BitmapDecoder, Windows.Foundation, ContentType=WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.SoftwareBitmap, Windows.Foundation, ContentType=WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.BitmapPixelFormat, Windows.Foundation, ContentType=WindowsRuntime] | Out-Null
[Windows.Globalization.Language, Windows.Foundation, ContentType=WindowsRuntime] | Out-Null

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {{
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
}})[0]

function Await($WinRtTask, $ResultType) {{
    $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
    $netTask = $asTask.Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    return $netTask.Result
}}

$lang = New-Object Windows.Globalization.Language("es-ES")
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)
if ($null -eq $engine) {{
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
}}

$paths = @(ConvertFrom-Json '{lista_json.replace("'", "''")}')
$resultados = @()

foreach ($imgPathObj in $paths) {{
    $imgPath = [string]$imgPathObj
    $fs = [System.IO.File]::OpenRead($imgPath)
    $stream = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($fs)
    $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    if ($bitmap.BitmapPixelFormat -ne [Windows.Graphics.Imaging.BitmapPixelFormat]::Bgra8) {{
        $bitmap = [Windows.Graphics.Imaging.SoftwareBitmap]::Convert($bitmap, [Windows.Graphics.Imaging.BitmapPixelFormat]::Bgra8)
    }}
    $ocrResult = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])

    $words = @()
    foreach ($line in $ocrResult.Lines) {{
        foreach ($w in $line.Words) {{
            $words += [PSCustomObject]@{{
                text = [string]$w.Text
                x0 = [double]$w.BoundingRect.X
                top = [double]$w.BoundingRect.Y
                width = [double]$w.BoundingRect.Width
                height = [double]$w.BoundingRect.Height
            }}
        }}
    }}
    $resultados += [PSCustomObject]@{{
        path = $imgPath
        words = $words
    }}
    $stream.Dispose()
    $fs.Dispose()
}}

$jsonOut = ConvertTo-Json -InputObject @($resultados) -Depth 5 -Compress
[System.IO.File]::WriteAllText('{str(out_json_path).replace("'", "''")}', $jsonOut, [System.Text.UTF8Encoding]::new($false))
"""
    with tempfile.NamedTemporaryFile("w", suffix=".ps1", delete=False, encoding="utf-8") as tf:
        tf.write(ps_script)
        ps_path = Path(tf.name)

    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ps_path)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=180,
        )
        if proc.returncode != 0 or not out_json_path.exists():
            return {}
        contenido = out_json_path.read_text(encoding="utf-8").strip()
        if not contenido:
            return {}
        items = json.loads(contenido)
        if isinstance(items, dict):
            items = [items]
        return {it["path"]: it.get("words", []) for it in items if "path" in it}
    except Exception:
        return {}
    finally:
        ps_path.unlink(missing_ok=True)
        out_json_path.unlink(missing_ok=True)


def _ejecutar_ocr_tesseract(rutas_imagenes: List[Path]) -> Dict[str, List[Dict[str, Any]]]:
    """Ejecuta Tesseract OCR (para Linux / Streamlit Cloud) retornando palabras con coordenadas."""
    try:
        import pytesseract
        from pytesseract import Output
    except ImportError:
        return {}

    resultados: Dict[str, List[Dict[str, Any]]] = {}
    for img_path in rutas_imagenes:
        try:
            with Image.open(img_path) as img:
                try:
                    data = pytesseract.image_to_data(img, lang="spa", output_type=Output.DICT)
                except Exception:
                    data = pytesseract.image_to_data(img, output_type=Output.DICT)
            words: List[Dict[str, Any]] = []
            n = len(data.get("text", []))
            for i in range(n):
                txt = str(data["text"][i] or "").strip()
                if not txt:
                    continue
                words.append(
                    {
                        "text": txt,
                        "x0": float(data["left"][i]),
                        "top": float(data["top"][i]),
                        "width": float(data["width"][i]),
                        "height": float(data["height"][i]),
                    }
                )
            resultados[str(img_path)] = words
        except Exception:
            resultados[str(img_path)] = []
    return resultados


def _ejecutar_ocr(rutas_imagenes: List[Path]) -> Dict[str, List[Dict[str, Any]]]:
    """Selecciona el motor OCR disponible según el sistema operativo (Windows OCR o Tesseract)."""
    if sys.platform == "win32":
        res = _ejecutar_ocr_windows(rutas_imagenes)
        if res:
            return res
    return _ejecutar_ocr_tesseract(rutas_imagenes)


def _extraer_de_palabras_ocr(words: List[Dict[str, Any]], etiqueta_pag: str) -> List[FilaCruda]:
    """Reconstruye filas de tabla a partir de palabras OCR usando tolerancia vertical."""
    if not words:
        return []
    # Tolerancia vertical proporcional a altura de texto OCR
    alturas = [w.get("height", 18.0) for w in words if w.get("height", 0) > 0]
    tol_y = max(8.0, (sum(alturas) / len(alturas)) * 0.6) if alturas else 12.0

    words_sorted = sorted(words, key=lambda w: (w["top"], w["x0"]))
    lineas: List[List[Dict[str, Any]]] = []
    linea_actual: List[Dict[str, Any]] = []
    y_ref: Optional[float] = None

    for w in words_sorted:
        if y_ref is None or abs(w["top"] - y_ref) <= tol_y:
            linea_actual.append(w)
            if y_ref is None:
                y_ref = w["top"]
        else:
            lineas.append(sorted(linea_actual, key=lambda x: x["x0"]))
            linea_actual = [w]
            y_ref = w["top"]
    if linea_actual:
        lineas.append(sorted(linea_actual, key=lambda x: x["x0"]))

    filas: List[FilaCruda] = []
    for ln in lineas:
        texto_ln = " ".join(w["text"] for w in ln)
        # Normalizar separadores OCR comunes en códigos (ej. "01,01" -> "01.01", "O1.01" -> "01.01")
        texto_ln = re.sub(r"^([O0]\d)[\.,](\d{2})", lambda m: m.group(1).replace("O", "0") + "." + m.group(2), texto_ln)
        res = _parsear_linea_texto_presupuesto(texto_ln)
        if not res:
            continue
        tipo, f = res
        f.origen = etiqueta_pag
        if tipo == "FILA":
            filas.append(f)
        elif tipo == "CONTINUACION" and filas and not es_fila_total_o_recurso("", f.descripcion, ""):
            if len(f.descripcion) < 90 and not any(k in normalizar_basico(f.descripcion) for k in ("PAGINA", "PRESUPUESTO", "PROYECTO", "FECHA")):
                filas[-1].descripcion = f"{filas[-1].descripcion} {f.descripcion}".strip()
    return filas


def leer_presupuesto_pdf(ruta_pdf: str | Path) -> ResultadoPresupuesto:
    """Lee un presupuesto en PDF digital o escaneado (aplicando OCR automáticamente si es necesario)."""
    ruta = Path(ruta_pdf)
    if not ruta.exists():
        raise FileNotFoundError(f"No se encontró el PDF en: {ruta}")

    filas_por_pagina: Dict[int, List[FilaCruda]] = {}
    paginas_escaneadas: List[int] = []
    paginas_detectadas: List[str] = []

    with pdfplumber.open(str(ruta)) as pdf:
        for i, page in enumerate(pdf.pages):
            etiqueta = f"Página {i + 1}"
            texto = (page.extract_text() or "").strip()

            # Si tiene muy poco texto, marcar para OCR
            if len(texto) < 30:
                paginas_escaneadas.append(i)
                continue

            tablas = page.extract_tables() or []
            filas_pag = _extraer_de_tablas_pdf(tablas, etiqueta) if tablas else []
            con_cod = sum(1 for f in filas_pag if es_codigo_jerarquico(f.codigo))

            if con_cod < 2:
                words = page.extract_words() or []
                filas_pal = _extraer_de_palabras_pdf(words, etiqueta)
                if sum(1 for f in filas_pal if es_codigo_jerarquico(f.codigo)) > con_cod:
                    filas_pag = filas_pal

            if any(es_codigo_jerarquico(f.codigo) for f in filas_pag):
                filas_por_pagina[i] = filas_pag
                paginas_detectadas.append(etiqueta)

    # Procesar páginas escaneadas con pypdfium2 + Windows OCR
    if paginas_escaneadas:
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_doc = pdfium.PdfDocument(str(ruta))
            rutas_img: List[Path] = []
            mapa_img_pag: Dict[str, int] = {}
            try:
                for p_idx in paginas_escaneadas:
                    page_pdf = pdf_doc[p_idx]
                    bitmap = page_pdf.render(scale=3.0)  # ~216 DPI para OCR nítido de tablas
                    pil_img = bitmap.to_pil()
                    img_path = Path(tmpdir) / f"pag_{p_idx + 1}.png"
                    pil_img.save(str(img_path))
                    rutas_img.append(img_path)
                    mapa_img_pag[str(img_path)] = p_idx
            finally:
                pdf_doc.close()

            ocr_resultados = _ejecutar_ocr(rutas_img)
            for img_str, words in ocr_resultados.items():
                p_idx = mapa_img_pag.get(img_str, -1)
                if p_idx < 0:
                    continue
                etiqueta = f"Página {p_idx + 1} (OCR)"
                filas_ocr = _extraer_de_palabras_ocr(words, etiqueta)
                if any(es_codigo_jerarquico(f.codigo) for f in filas_ocr):
                    filas_por_pagina[p_idx] = filas_ocr
                    paginas_detectadas.append(etiqueta)

    # Unir en orden original de páginas
    filas_totales: List[FilaCruda] = []
    for p_idx in sorted(filas_por_pagina.keys()):
        filas_totales.extend(filas_por_pagina[p_idx])

    return clasificar_filas_presupuesto(filas_totales, origenes_detectados=paginas_detectadas)

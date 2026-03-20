from __future__ import annotations

import re
import unicodedata
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from openpyxl import load_workbook


# ============================================================
# CONFIGURACION GENERAL
# ============================================================
BASE_DIR = Path(__file__).resolve().parent
ARCHIVO_ENTRADA = BASE_DIR / "Bases consolidadas a Diciembre 2025.xlsx"
ARCHIVO_SALIDA = BASE_DIR / "Bases consolidadas a Diciembre 2025 - homologacion parte 1_v4.xlsx"
ARCHIVO_AUDITORIA = BASE_DIR / "auditoria_homologacion_parte2_v4.csv"
ARCHIVO_RESUMEN = BASE_DIR / "resumen_homologacion_parte2_v4.txt"

# True: solo llena filas donde los 4 campos esten vacios.
# False: permite sobreescribir esos 4 campos.
SOLO_SI_VACIO = True

# True: calcula matches pero no guarda el Excel final.
DRY_RUN = False


TIPO_7_OTROS = "7. OTROS CONCEPTOS (IPS, EMPRESAS, PARTICULARES, MAGISTERIO, SIN CLASIFICAR)"
NJ_SIN_CLASIFICAR = "SIN CLASIFICAR"

TIPOS_OBJETIVO = {
    TIPO_7_OTROS,
    "4. PC Y MP",
}

CAMPOS_HOMOLOGAR = ["DEUDOR CORREGIDO", "TIPO", "SUBTIPO", "NJ DEUDOR"]

COLUMNAS_REQUERIDAS = [
    "NIT DEL DEUDOR",
    "DIGITO DE VERIFICACION NIT DEL DEUDOR",
    "NOMBRE DEL DEUDOR",
    "DEUDOR CORREGIDO",
    "TIPO",
    "SUBTIPO",
    "NJ DEUDOR",
]

HOJAS_HISTORICO = [
    "BASE JUNIO 2025",
    "BASE DICIEMBRE 2024 ",
]

HOJA_OBJETIVO = "BASE DICIEMBRE 2025"
MAX_FILAS_CABECERA = 10


@dataclass
class HistRecord:
    nit_norm: str
    dv_nit_norm: str
    nombre_norm: str
    deudor_corregido: Optional[str]
    tipo: Optional[str]
    subtipo: Optional[str]
    nj_deudor: Optional[str]
    hoja_origen: str
    fila_origen: int

    def payload(self) -> Dict[str, Optional[str]]:
        return {
            "DEUDOR CORREGIDO": self.deudor_corregido,
            "TIPO": self.tipo,
            "SUBTIPO": self.subtipo,
            "NJ DEUDOR": self.nj_deudor,
        }


@dataclass
class MatchResult:
    metodo: str
    score: Optional[float]
    record: Optional[HistRecord]
    payload_override: Optional[Dict[str, Optional[str]]] = None

    def payload(self) -> Dict[str, Optional[str]]:
        if self.payload_override is not None:
            return self.payload_override
        if self.record is None:
            raise ValueError("El match no tiene record ni payload_override.")
        return self.record.payload()


@dataclass
class HistoricoBuildResult:
    mapa_nit: Dict[str, HistRecord]
    mapa_nombre_dv: Dict[Tuple[str, str], HistRecord]
    stats_historico: Counter
    stats_historico_por_hoja: Dict[str, Counter]


@dataclass
class UpdateCalcResult:
    updates: Dict[int, Dict[str, Optional[str]]]
    auditoria: List[Dict[str, object]]
    stats: Counter
    stats_historico: Counter
    stats_historico_por_hoja: Dict[str, Counter]


def normalizar_texto(valor) -> str:
    if valor is None:
        return ""
    texto = str(valor).upper().strip()
    texto = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode("ascii")
    texto = re.sub(r"[^A-Z0-9 ]+", " ", texto)
    texto = re.sub(r"\s+", " ", texto).strip()
    return texto


def normalizar_nit(valor) -> str:
    if valor is None:
        return ""
    texto = str(valor).strip()
    if texto.endswith(".0"):
        texto = texto[:-2]
    texto = re.sub(r"\D+", "", texto)
    return texto


def normalizar_dv(valor) -> str:
    if valor is None:
        return ""
    texto = str(valor).strip().upper()
    if texto.endswith(".0"):
        texto = texto[:-2]
    texto = re.sub(r"[^A-Z0-9]+", "", texto)
    return texto


def esta_vacio(valor) -> bool:
    return valor is None or str(valor).strip() == ""


def detectar_fila_header(ws) -> Tuple[int, Dict[str, int]]:
    for fila in range(1, min(ws.max_row, MAX_FILAS_CABECERA) + 1):
        valores = [ws.cell(fila, col).value for col in range(1, ws.max_column + 1)]
        if all(col in valores for col in COLUMNAS_REQUERIDAS):
            indices = {valor: idx for idx, valor in enumerate(valores) if valor is not None}
            return fila, indices
    raise ValueError(f"No se encontro la fila de encabezados en la hoja '{ws.title}'.")


def iterar_filas(ws, header_row: int):
    for fila_idx, fila in enumerate(
        ws.iter_rows(min_row=header_row + 1, values_only=True),
        start=header_row + 1,
    ):
        yield fila_idx, fila


def construir_historico(wb_ro) -> HistoricoBuildResult:
    mapa_nit: Dict[str, HistRecord] = {}
    mapa_nombre_dv: Dict[Tuple[str, str], HistRecord] = {}
    stats_historico: Counter = Counter()
    stats_historico_por_hoja: Dict[str, Counter] = {}

    for hoja in HOJAS_HISTORICO:
        ws = wb_ro[hoja]
        header_row, idx = detectar_fila_header(ws)
        hoja_stats = Counter()

        for fila_idx, fila in iterar_filas(ws, header_row):
            hoja_stats["filas_leidas"] += 1
            stats_historico["filas_leidas"] += 1

            tipo = fila[idx["TIPO"]]
            if tipo not in TIPOS_OBJETIVO:
                hoja_stats["tipo_no_objetivo"] += 1
                stats_historico["tipo_no_objetivo"] += 1
                continue

            hoja_stats["tipo_objetivo"] += 1
            stats_historico["tipo_objetivo"] += 1

            record = HistRecord(
                nit_norm=normalizar_nit(fila[idx["NIT DEL DEUDOR"]]),
                dv_nit_norm=normalizar_dv(fila[idx["DIGITO DE VERIFICACION NIT DEL DEUDOR"]]),
                nombre_norm=normalizar_texto(fila[idx["NOMBRE DEL DEUDOR"]]),
                deudor_corregido=fila[idx["DEUDOR CORREGIDO"]],
                tipo=fila[idx["TIPO"]],
                subtipo=fila[idx["SUBTIPO"]],
                nj_deudor=fila[idx["NJ DEUDOR"]],
                hoja_origen=hoja,
                fila_origen=fila_idx,
            )

            if all(esta_vacio(record.payload()[campo]) for campo in CAMPOS_HOMOLOGAR):
                hoja_stats["sin_datos_homologables"] += 1
                stats_historico["sin_datos_homologables"] += 1
                continue

            hoja_stats["registros_utiles"] += 1
            stats_historico["registros_utiles"] += 1

            if record.nit_norm:
                if record.nit_norm not in mapa_nit:
                    mapa_nit[record.nit_norm] = record
                    hoja_stats["nits_unicos_agregados"] += 1
                    stats_historico["nits_unicos_agregados"] += 1
                else:
                    hoja_stats["nits_duplicados"] += 1
                    stats_historico["nits_duplicados"] += 1
            else:
                hoja_stats["sin_nit"] += 1
                stats_historico["sin_nit"] += 1

            if record.nombre_norm:
                clave_nombre_dv = (record.nombre_norm, record.dv_nit_norm)
                if clave_nombre_dv not in mapa_nombre_dv:
                    mapa_nombre_dv[clave_nombre_dv] = record
                    hoja_stats["nombres_dv_unicos_agregados"] += 1
                    stats_historico["nombres_dv_unicos_agregados"] += 1
                else:
                    hoja_stats["nombres_dv_duplicados"] += 1
                    stats_historico["nombres_dv_duplicados"] += 1
            else:
                hoja_stats["sin_nombre"] += 1
                stats_historico["sin_nombre"] += 1

        stats_historico_por_hoja[hoja] = hoja_stats

    return HistoricoBuildResult(
        mapa_nit=mapa_nit,
        mapa_nombre_dv=mapa_nombre_dv,
        stats_historico=stats_historico,
        stats_historico_por_hoja=stats_historico_por_hoja,
    )


def buscar_mejor_match(
    nit_norm: str,
    dv_nit_norm: str,
    nombre_norm: str,
    mapa_nit: Dict[str, HistRecord],
    mapa_nombre_dv: Dict[Tuple[str, str], HistRecord],
) -> Optional[MatchResult]:
    # Regla 1: NIT exacto
    if nit_norm and nit_norm in mapa_nit:
        return MatchResult(
            metodo="nit_exacto",
            score=100.0,
            record=mapa_nit[nit_norm],
        )

    # Regla 2: NOMBRE + DV exactos
    clave_nombre_dv = (nombre_norm, dv_nit_norm)
    if nombre_norm and dv_nit_norm and clave_nombre_dv in mapa_nombre_dv:
        return MatchResult(
            metodo="nombre_exacto_dv",
            score=100.0,
            record=mapa_nombre_dv[clave_nombre_dv],
        )

    # Regla 3: sin fuzzy
    # Si no encontro match y el NIT tiene longitud 10,
    # asigna TIPO 7 y NJ DEUDOR = SIN CLASIFICAR.
    if len(nit_norm) == 10:
        return MatchResult(
            metodo="tipo_7_nj_sin_clasificar_por_longitud_nit_10",
            score=None,
            record=None,
            payload_override={
                "DEUDOR CORREGIDO": None,
                "TIPO": TIPO_7_OTROS,
                "SUBTIPO": None,
                "NJ DEUDOR": NJ_SIN_CLASIFICAR,
            },
        )

    return None


def calcular_updates(path_entrada: Path, solo_si_vacio: bool = True) -> UpdateCalcResult:
    wb_ro = load_workbook(path_entrada, read_only=True, data_only=True)
    historico = construir_historico(wb_ro)

    ws = wb_ro[HOJA_OBJETIVO]
    header_row, idx = detectar_fila_header(ws)

    updates: Dict[int, Dict[str, Optional[str]]] = {}
    auditoria: List[Dict[str, object]] = []
    stats = Counter()

    for fila_idx, fila in iterar_filas(ws, header_row):
        stats["filas_objetivo_leidas"] += 1

        if solo_si_vacio and any(not esta_vacio(fila[idx[campo]]) for campo in CAMPOS_HOMOLOGAR):
            stats["omitidas_ya_llenas"] += 1
            continue

        stats["filas_elegibles"] += 1

        nit_norm = normalizar_nit(fila[idx["NIT DEL DEUDOR"]])
        dv_nit_norm = normalizar_dv(fila[idx["DIGITO DE VERIFICACION NIT DEL DEUDOR"]])
        nombre_norm = normalizar_texto(fila[idx["NOMBRE DEL DEUDOR"]])

        match = buscar_mejor_match(
            nit_norm=nit_norm,
            dv_nit_norm=dv_nit_norm,
            nombre_norm=nombre_norm,
            mapa_nit=historico.mapa_nit,
            mapa_nombre_dv=historico.mapa_nombre_dv,
        )

        if match is None:
            stats["sin_match"] += 1
            continue

        updates[fila_idx] = match.payload()
        stats[match.metodo] += 1

        auditoria.append(
            {
                "fila_objetivo": fila_idx,
                "metodo": match.metodo,
                "score": match.score,
                "nit_objetivo": nit_norm,
                "dv_nit_objetivo": dv_nit_norm,
                "nombre_objetivo": fila[idx["NOMBRE DEL DEUDOR"]],
                "hoja_origen": match.record.hoja_origen if match.record else "",
                "fila_origen": match.record.fila_origen if match.record else "",
                "deudor_corregido": match.payload().get("DEUDOR CORREGIDO"),
                "tipo": match.payload().get("TIPO"),
                "subtipo": match.payload().get("SUBTIPO"),
                "nj_deudor": match.payload().get("NJ DEUDOR"),
            }
        )

    stats["total_updates"] = len(updates)
    wb_ro.close()

    return UpdateCalcResult(
        updates=updates,
        auditoria=auditoria,
        stats=stats,
        stats_historico=historico.stats_historico,
        stats_historico_por_hoja=historico.stats_historico_por_hoja,
    )


def aplicar_updates(path_entrada: Path, path_salida: Path, updates: Dict[int, Dict[str, Optional[str]]]):
    wb = load_workbook(path_entrada)
    ws = wb[HOJA_OBJETIVO]
    _, idx = detectar_fila_header(ws)

    for fila_idx, payload in updates.items():
        for campo, valor in payload.items():
            if valor is not None:
                col_idx = idx[campo] + 1
                ws.cell(row=fila_idx, column=col_idx).value = valor

    wb.save(path_salida)
    wb.close()


def guardar_auditoria_csv(path_csv: Path, auditoria: List[Dict[str, object]]):
    import csv

    if not auditoria:
        return

    campos = list(auditoria[0].keys())
    with path_csv.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=campos)
        writer.writeheader()
        writer.writerows(auditoria)


def pct(numerador: int, denominador: int) -> float:
    if denominador == 0:
        return 0.0
    return (numerador / denominador) * 100


def construir_resumen(result: UpdateCalcResult) -> str:
    stats = result.stats
    hist = result.stats_historico

    lineas: List[str] = []
    lineas.append("=" * 80)
    lineas.append("HOMOLOGACION PARTE 2 - RESUMEN")
    lineas.append("=" * 80)
    lineas.append(f"Archivo entrada   : {ARCHIVO_ENTRADA}")
    lineas.append(f"Archivo salida    : {ARCHIVO_SALIDA}")
    lineas.append(f"Archivo auditoria : {ARCHIVO_AUDITORIA}")
    lineas.append(f"Archivo resumen   : {ARCHIVO_RESUMEN}")
    lineas.append(f"Solo si vacio     : {SOLO_SI_VACIO}")
    lineas.append(f"Dry run           : {DRY_RUN}")
    lineas.append("")

    total_hist = hist.get("filas_leidas", 0)
    tipo_obj = hist.get("tipo_objetivo", 0)
    registros_utiles = hist.get("registros_utiles", 0)

    lineas.append("[1] CREACION DEL HISTORICO")
    lineas.append(f"Total filas leidas en historico                 : {total_hist}")
    lineas.append(
        f"Filas con TIPO objetivo                         : {tipo_obj} ({pct(tipo_obj, total_hist):.2f}%)"
    )
    lineas.append(
        f"Filas utiles para homologar                     : {registros_utiles} ({pct(registros_utiles, total_hist):.2f}% sobre base historica total | {pct(registros_utiles, tipo_obj):.2f}% sobre TIPO objetivo)"
    )
    lineas.append(f"NIT unicos agregados al historico               : {hist.get('nits_unicos_agregados', 0)}")
    lineas.append(f"Combinaciones nombre + DV agregadas             : {hist.get('nombres_dv_unicos_agregados', 0)}")
    lineas.append(f"Registros historicos sin datos homologables     : {hist.get('sin_datos_homologables', 0)}")
    lineas.append(f"Registros historicos con NIT duplicado          : {hist.get('nits_duplicados', 0)}")
    lineas.append(f"Registros historicos con nombre + DV duplicado  : {hist.get('nombres_dv_duplicados', 0)}")
    lineas.append("")
    lineas.append("Detalle por hoja del historico:")

    for hoja, hoja_stats in result.stats_historico_por_hoja.items():
        h_total = hoja_stats.get("filas_leidas", 0)
        h_tipo = hoja_stats.get("tipo_objetivo", 0)
        h_util = hoja_stats.get("registros_utiles", 0)

        lineas.append(f"  - {hoja}")
        lineas.append(f"      filas leidas              : {h_total}")
        lineas.append(f"      TIPO objetivo             : {h_tipo} ({pct(h_tipo, h_total):.2f}%)")
        lineas.append(
            f"      filas utiles homologables : {h_util} ({pct(h_util, h_total):.2f}% sobre hoja | {pct(h_util, h_tipo):.2f}% sobre TIPO objetivo)"
        )
        lineas.append(f"      NIT unicos agregados      : {hoja_stats.get('nits_unicos_agregados', 0)}")
        lineas.append(f"      nombre + DV agregados     : {hoja_stats.get('nombres_dv_unicos_agregados', 0)}")

    lineas.append("")

    total_obj = stats.get("filas_objetivo_leidas", 0)
    elegibles = stats.get("filas_elegibles", 0)
    omitidas = stats.get("omitidas_ya_llenas", 0)
    nit_exacto = stats.get("nit_exacto", 0)
    nombre_exacto_dv = stats.get("nombre_exacto_dv", 0)
    regla_3 = stats.get("tipo_7_nj_sin_clasificar_por_longitud_nit_10", 0)
    sin_match = stats.get("sin_match", 0)
    total_updates = stats.get("total_updates", 0)

    lineas.append("[2] RELLENO FINAL EN BASE DICIEMBRE 2025")
    lineas.append(f"Total filas leidas en hoja objetivo             : {total_obj}")
    lineas.append(
        f"Filas omitidas por ya tener datos               : {omitidas} ({pct(omitidas, total_obj):.2f}%)"
    )
    lineas.append(
        f"Filas elegibles para buscar match               : {elegibles} ({pct(elegibles, total_obj):.2f}%)"
    )
    lineas.append(
        f"Total filas actualizadas                        : {total_updates} ({pct(total_updates, elegibles):.2f}% sobre elegibles | {pct(total_updates, total_obj):.2f}% sobre base objetivo total)"
    )
    lineas.append(
        f"Relleno por NIT exacto                          : {nit_exacto} ({pct(nit_exacto, elegibles):.2f}% sobre elegibles | {pct(nit_exacto, total_updates):.2f}% de las actualizaciones)"
    )
    lineas.append(
        f"Relleno por nombre exacto + DV exacto           : {nombre_exacto_dv} ({pct(nombre_exacto_dv, elegibles):.2f}% sobre elegibles | {pct(nombre_exacto_dv, total_updates):.2f}% de las actualizaciones)"
    )
    lineas.append(
        f"Regla 3: TIPO 7 + NJ SIN CLASIFICAR por NIT=10  : {regla_3} ({pct(regla_3, elegibles):.2f}% sobre elegibles | {pct(regla_3, total_updates):.2f}% de las actualizaciones)"
    )
    lineas.append(
        f"Filas elegibles sin match                       : {sin_match} ({pct(sin_match, elegibles):.2f}%)"
    )
    lineas.append("=" * 80)

    return "\n".join(lineas)


def guardar_resumen(path_resumen: Path, contenido: str):
    path_resumen.write_text(contenido, encoding="utf-8")


def validar_rutas():
    if not ARCHIVO_ENTRADA.exists():
        raise FileNotFoundError(
            "No se encontro el archivo de entrada. "
            f"Verifica esta ruta dentro del script: {ARCHIVO_ENTRADA}"
        )


def main():
    validar_rutas()

    result = calcular_updates(ARCHIVO_ENTRADA, solo_si_vacio=SOLO_SI_VACIO)
    resumen = construir_resumen(result)
    print(resumen)

    guardar_resumen(ARCHIVO_RESUMEN, resumen)
    print(f"\nResumen guardado en: {ARCHIVO_RESUMEN}")

    guardar_auditoria_csv(ARCHIVO_AUDITORIA, result.auditoria)
    print(f"Auditoria guardada en: {ARCHIVO_AUDITORIA}")

    if not DRY_RUN:
        aplicar_updates(ARCHIVO_ENTRADA, ARCHIVO_SALIDA, result.updates)
        print(f"Archivo Excel guardado en: {ARCHIVO_SALIDA}")
    else:
        print("DRY_RUN=True, no se genero archivo Excel de salida.")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""Genera albor_referencias.json deduplicado a partir del Excel oficial de Albor."""

from __future__ import annotations

import datetime as dt
import json
import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_CANDIDATES = [
    BASE_DIR / "ImportacionCosecha 2627_ok.xlsx",
    BASE_DIR / "ImportacionCosecha.xlsx",
]
SOURCE_XLSX = next((p for p in DEFAULT_CANDIDATES if p.exists()), DEFAULT_CANDIDATES[-1])
PADRON_CHOFERES_XLSX = BASE_DIR / "Padron_choferes.xlsx"
OUTPUT_JSON = BASE_DIR / "albor_referencias.json"

# Mapeo completo de las 38 columnas de la hoja 'Referencias' (1-based) a claves semanticas en JSON.
# Las columnas identicas apuntan a la misma clave para no duplicar peso en el JSON,
# y REF_COLUMNS_SPEC permite reconstruir las 38 columnas exactas al exportar la pestaña 'Referencias'.
REF_COLUMNS_SPEC: list[tuple[int, str, str]] = [
    (1, "Código tipo de comprobante", "tipo_comprobante"),                        # A
    (2, "Tipo CPE", "tipo_cpe"),                                                  # B
    (3, "Numerador CPE", "sucursal_cpe"),                                         # C
    (4, "Código socio", "socio"),                                                 # D
    (5, "Código campaña", "campana"),                                             # E
    (6, "Código especie", "especie"),                                             # F
    (7, "Tipo de Grano", "tipo_grano"),                                            # G
    (8, "Código cultivo", "cultivo"),                                             # H
    (9, "Código depósito", "deposito"),                                           # I
    (10, "Código contrato", "contrato"),                                          # J
    (11, "Código contratista", "contratista"),                                    # K
    (12, "Código embolsador", "embolsador"),                                      # L
    (13, "Código variedad semilla", "variedad_semilla"),                          # M
    (14, "Código personal controlador", "controlador"),                           # N
    (15, "Código transportista", "transportista"),                                # O
    (16, "Código intermediario flete", "transportista"),                          # P (identica a O)
    (17, "Mercaderia No Fumigada", "si_no"),                                      # Q
    (18, "Código entregador", "entregador_remitente"),                            # R
    (19, "Código intermediario", "entregador_remitente"),                         # S (identica a R)
    (20, "Código remitente", "entregador_remitente"),                             # T (identica a R)
    (21, "Código Remitente Comercial Venta Secundaria", "remitente_sec_dest"),    # U
    (22, "Código Remitente Comercial Venta Secundaria 2", "remitente_sec_dest"),  # V (identica a U)
    (23, "Código Recibidor", "remitente_sec_dest"),                               # W (identica a U)
    (24, "Código puerto", "puerto"),                                              # X
    (25, "Realiza la solicitud como Productor", "si_no"),                         # Y (identica a Q)
    (26, "Código país", "pais"),                                                  # Z
    (27, "Código provincia", "provincia"),                                        # AA
    (28, "Código localidad procedencia", "localidad"),                            # AB
    (29, "Código partido", "partido"),                                            # AC
    (30, "Código destinatario/mercado a termino", "remitente_sec_dest"),          # AD (identica a U)
    (31, "Código destino", "destino"),                                            # AE
    (32, "Tipo de Flete", "tipo_flete"),                                          # AF
    (33, "Código CATAC", "catac"),                                                # AG
    (34, "Chofer (CUIT)", "chofer"),                                              # AH
    (35, "Código Personal Chofer", "personal_chofer"),                            # AI
    (36, "Código Camión Personal", "camion_personal"),                            # AJ
    (37, "Código corredor", "corredor"),                                          # AK
    (38, "Código extractor", "extractor"),                                        # AL
]

# Primera aparicion de cada clave para poblar lists sin releer columnas identicas
REFERENCIAS_MAP: dict[str, tuple[int, str]] = {}
for _col_idx, _hdr, _key in REF_COLUMNS_SPEC:
    if _key not in REFERENCIAS_MAP:
        REFERENCIAS_MAP[_key] = (_col_idx, _hdr)


def load_workbook_safe(path: Path) -> tuple[openpyxl.Workbook, Path | None]:
    """Abre el .xlsx directamente o via copia FileShare.ReadWrite si Excel lo tiene abierto."""
    try:
        return openpyxl.load_workbook(path, read_only=True, data_only=True), None
    except PermissionError:
        fd, tmp_name = tempfile.mkstemp(prefix="albor_refs_", suffix=".xlsx")
        os.close(fd)
        tmp_path = Path(tmp_name)
        ps_cmd = (
            f"$fs=[System.IO.File]::Open('{str(path).replace("'", "''")}',"
            "[System.IO.FileMode]::Open,[System.IO.FileAccess]::Read,"
            "([System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete));"
            f"$out=[System.IO.File]::Create('{str(tmp_path).replace("'", "''")}');"
            "$fs.CopyTo($out);$out.Close();$fs.Close()"
        )
        subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_cmd],
            check=True,
        )
        return openpyxl.load_workbook(tmp_path, read_only=True, data_only=True), tmp_path


def dedup_preserve_order(values: list[str]) -> list[str]:
    seen: set[str] = set()
    result: list[str] = []
    for raw in values:
        clean = str(raw).strip()
        if not clean or clean in seen:
            continue
        seen.add(clean)
        result.append(clean)
    return result


def load_padron_choferes_patentes(padron_path: Path = PADRON_CHOFERES_XLSX) -> dict[str, list[str]]:
    """Lee Padron_choferes.xlsx y devuelve {cuit_digits: [PATENTE_CAMION, PATENTE_ACOPLADO]} en mayúsculas."""
    if not padron_path or not padron_path.exists():
        return {}
    wb, tmp_path = load_workbook_safe(padron_path)
    try:
        ws = wb["Albor"] if "Albor" in wb.sheetnames else wb[wb.sheetnames[0]]
        rows_iter = ws.iter_rows(values_only=True)
        header_row = next(rows_iter, None)
        if not header_row:
            return {}
        norm_headers = [str(h or "").strip().lower() for h in header_row]

        def find_idx(candidates: list[str], exclude: list[str] | None = None) -> int | None:
            excl = exclude or []
            for cand in candidates:
                for i, h in enumerate(norm_headers):
                    if h == cand:
                        return i
            for cand in candidates:
                for i, h in enumerate(norm_headers):
                    if cand in h and not any(ex in h for ex in excl):
                        return i
            return None

        cuit_idx = find_idx(["cuit"])
        pat_idx = find_idx(["patente", "patente_camion", "patente camion", "chasis"], exclude=["acoplado"])
        aco_idx = find_idx(["patente_acoplado", "patente acoplado", "acoplado"])
        if cuit_idx is None or pat_idx is None:
            raise ValueError(f"Columnas CUIT/Patente no encontradas en {padron_path.name}: {norm_headers}")

        patentes_map: dict[str, list[str]] = {}
        for row in rows_iter:
            if not row or cuit_idx >= len(row):
                continue
            raw_cuit = str(row[cuit_idx] or "").strip()
            digits = re.sub(r"\D", "", raw_cuit)
            if len(digits) < 8:
                continue
            pat = str(row[pat_idx] or "").strip().upper() if pat_idx < len(row) else ""
            aco = str(row[aco_idx] or "").strip().upper() if (aco_idx is not None and aco_idx < len(row)) else ""
            if pat or aco:
                patentes_map[digits] = [pat, aco]
        return patentes_map
    finally:
        wb.close()
        if tmp_path and tmp_path.exists():
            tmp_path.unlink(missing_ok=True)


def build_referencias_json(
    xlsx_path: Path = SOURCE_XLSX,
    out_path: Path = OUTPUT_JSON,
    padron_path: Path = PADRON_CHOFERES_XLSX,
) -> dict:
    wb, tmp_path = load_workbook_safe(xlsx_path)
    try:
        ws_main = wb["Cosechas a importar"]
        ws_refs = wb["Referencias"]

        first_row = next(ws_main.iter_rows(min_row=1, max_row=1, values_only=True))
        headers = [str(v).strip() if v is not None else "" for v in first_row]
        while headers and headers[-1] == "":
            headers.pop()

        if len(headers) != 90:
            raise ValueError(f"Se esperaban 90 columnas en 'Cosechas a importar', pero se encontraron {len(headers)}.")

        # Leer todas las columnas necesarias de Referencias en una sola pasada
        max_col = max(col_idx for col_idx, _ in REFERENCIAS_MAP.values())
        col_buckets: dict[int, list[str]] = {col_idx: [] for col_idx, _ in REFERENCIAS_MAP.values()}

        ref_rows = ws_refs.iter_rows(min_row=1, max_col=max_col, values_only=True)
        ref_header_row = next(ref_rows)
        for key, (col_idx, expected_hdr) in REFERENCIAS_MAP.items():
            actual_hdr = str(ref_header_row[col_idx - 1] or "").strip()
            if actual_hdr != expected_hdr:
                raise ValueError(
                    f"Header inesperado en Referencias col {col_idx} ({key}): "
                    f"esperaba {expected_hdr!r}, encontre {actual_hdr!r}"
                )

        for row in ref_rows:
            for col_idx in col_buckets:
                val = row[col_idx - 1] if col_idx - 1 < len(row) else None
                if val is not None:
                    s = str(val).strip()
                    if s:
                        col_buckets[col_idx].append(s)

        lists: dict[str, list[str]] = {}
        for key, (col_idx, _) in REFERENCIAS_MAP.items():
            items = dedup_preserve_order(col_buckets[col_idx])
            if key == "si_no" and not items:
                items = ["Sí", "No"]
            lists[key] = items

        ref_headers = [hdr for _, hdr, _ in REF_COLUMNS_SPEC]
        ref_col_keys = [key for _, _, key in REF_COLUMNS_SPEC]
        chofer_patentes = load_padron_choferes_patentes(padron_path)

        payload = {
            "version": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
            "source": xlsx_path.name,
            "headers": headers,
            "refHeaders": ref_headers,
            "refColKeys": ref_col_keys,
            "lists": lists,
            "choferPatentes": chofer_patentes,
        }
        if chofer_patentes and padron_path and padron_path.exists():
            payload["padronChoferesSource"] = padron_path.name

        out_path.write_text(
            json.dumps(payload, ensure_ascii=False, separators=(",", ":")),
            encoding="utf-8",
        )
        return payload
    finally:
        wb.close()
        if tmp_path and tmp_path.exists():
            tmp_path.unlink(missing_ok=True)


if __name__ == "__main__":
    src = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else SOURCE_XLSX
    padron = Path(sys.argv[2]).resolve() if len(sys.argv) > 2 else PADRON_CHOFERES_XLSX
    data = build_referencias_json(src, OUTPUT_JSON, padron)
    size_kb = OUTPUT_JSON.stat().st_size / 1024
    print(
        f"Generado {OUTPUT_JSON.name} desde {src.name} ({size_kb:.1f} KB), "
        f"{len(data['headers'])} headers, {len(data['refHeaders'])} cols Referencias, "
        f"{len(data.get('choferPatentes', {}))} patentes de choferes."
    )
    for k, v in data["lists"].items():
        print(f"  - {k}: {len(v)} items")

"""
parser606.py
Parsea archivos TXT del Formato 606 de la DGII (República Dominicana).

Formato de cabecera:
  606|RNC_DECLARANTE|PERIODO|CANTIDAD_REGISTROS

Formato de cada fila (pipe-separated, 21 campos):
  [0]  RNC/Cédula del suplidor
  [1]  Tipo de identificación (1=RNC, 2=Cédula)
  [2]  Tipo de bienes o servicios (02=servicios, etc.)
  [3]  NCF
  [4]  NCF modificado (nota de crédito/débito)
  [5]  Fecha de comprobante  (YYYYMMDD)
  [6]  Fecha de pago
  [7]  Monto facturado servicios
  [8]  Monto facturado bienes
  [9]  Total monto facturado
  [10] ITBIS facturado
  [11] ITBIS retenido
  [12] ITBIS sujeto a proporcionalidad
  [13] ITBIS llevado al costo
  [14] ITBIS por adelantar
  [15] ITBIS percibido en compras
  [16] Tipo de retención ISR
  [17] Monto retención renta
  [18] ISR percibido en compras
  [19] Impuesto selectivo al consumo
  [20] Otros impuestos/tasas
  [21] Monto propina legal
  [22] Forma de pago (01=efectivo, 02=cheque/transferencia, 03=tarjeta, ...)
"""

from typing import Optional

MESES = {
    "01": "Enero", "02": "Febrero", "03": "Marzo", "04": "Abril",
    "05": "Mayo",  "06": "Junio",   "07": "Julio", "08": "Agosto",
    "09": "Septiembre", "10": "Octubre", "11": "Noviembre", "12": "Diciembre",
}

TIPO_BIENES = {
    "01": "Gastos de personal",
    "02": "Gastos por trabajos, suministros y servicios",
    "03": "Arrendamientos",
    "04": "Gastos de activos fijos",
    "05": "Representación y similares",
    "06": "Otras deducciones admitidas",
    "07": "Gastos financieros",
    "08": "Extraordinarios",
    "09": "Compras y gastos que forman parte del costo de venta",
    "10": "Adquisiciones de activos",
    "11": "Gastos de seguros",
}

FORMA_PAGO = {
    "01": "Efectivo",
    "02": "Cheque / Transferencia / Depósito",
    "03": "Tarjeta de crédito / débito",
    "04": "Compra a crédito",
    "05": "Permuta",
    "06": "Nota de crédito",
    "07": "Mixto",
}


def _fmt_date(raw: str) -> str:
    """YYYYMMDD → DD/MM/YYYY"""
    raw = raw.strip()
    if len(raw) == 8:
        return f"{raw[6:8]}/{raw[4:6]}/{raw[0:4]}"
    return raw


def _safe_float(val: str) -> float:
    try:
        return float(val.strip()) if val.strip() else 0.0
    except ValueError:
        return 0.0


def _detect_form_type(header_code: str) -> str:
    codes = {
        "606": "Formato 606 — Gastos con NCF (Compras)",
        "607": "Formato 607 — Ventas con NCF",
        "608": "Formato 608 — Comprobantes anulados",
        "609": "Formato 609 — Pagos al exterior",
        "616": "Formato 616 — Retenciones del Estado",
    }
    return codes.get(header_code, f"Formulario DGII (código {header_code})")


def parse_606(content: str, rnc_suplidor: Optional[str] = None) -> dict:
    lines = [l.strip() for l in content.splitlines() if l.strip()]
    if not lines:
        raise ValueError("El archivo está vacío.")

    # Parse header
    header_parts = lines[0].split("|")
    if len(header_parts) < 3:
        raise ValueError("Cabecera inválida. Se esperaba: CODIGO|RNC|PERIODO[|CANTIDAD]")

    form_code   = header_parts[0].strip()
    rnc_decl    = header_parts[1].strip()
    periodo_raw = header_parts[2].strip()          # e.g. 202311
    total_reg   = int(header_parts[3]) if len(header_parts) > 3 and header_parts[3].strip().isdigit() else None

    if len(periodo_raw) != 6:
        raise ValueError(f"Período inválido: {periodo_raw}. Se esperaba YYYYMM.")

    year  = periodo_raw[:4]
    month = periodo_raw[4:]
    periodo_label = f"{MESES.get(month, month)} {year}"
    form_type = _detect_form_type(form_code)

    facturas = []
    for line in lines[1:]:
        parts = line.split("|")
        if len(parts) < 10:
            continue

        rnc    = parts[0].strip()
        tipo_id    = parts[1].strip()
        tipo_bien  = parts[2].strip()
        ncf        = parts[3].strip()
        ncf_mod    = parts[4].strip() if len(parts) > 4 else ""
        fecha      = _fmt_date(parts[5]) if len(parts) > 5 else ""
        fecha_pago = _fmt_date(parts[6]) if len(parts) > 6 and parts[6].strip() else ""
        monto_srv  = _safe_float(parts[7])  if len(parts) > 7  else 0.0
        monto_bien = _safe_float(parts[8])  if len(parts) > 8  else 0.0
        monto_tot  = _safe_float(parts[9])  if len(parts) > 9  else 0.0
        itbis      = _safe_float(parts[10]) if len(parts) > 10 else 0.0
        forma_pago_code = parts[22].strip() if len(parts) > 22 else ""

        row = {
            "rnc_suplidor":      rnc,
            "tipo_identificacion": "RNC" if tipo_id == "1" else "Cédula",
            "tipo_gasto":        TIPO_BIENES.get(tipo_bien, tipo_bien),
            "ncf":               ncf,
            "ncf_modificado":    ncf_mod,
            "fecha":             fecha,
            "fecha_pago":        fecha_pago,
            "monto_servicios":   monto_srv,
            "monto_bienes":      monto_bien,
            "monto_total":       monto_tot,
            "itbis":             itbis,
            "forma_pago":        FORMA_PAGO.get(forma_pago_code, forma_pago_code),
            "es_suplidor_filtrado": (rnc_suplidor is not None and rnc == rnc_suplidor),
        }
        facturas.append(row)

    # Apply filter if requested
    facturas_mostradas = facturas
    if rnc_suplidor:
        facturas_mostradas = [f for f in facturas if f["rnc_suplidor"] == rnc_suplidor]

    total_monto = sum(f["monto_total"] for f in facturas_mostradas)
    total_itbis = sum(f["itbis"] for f in facturas_mostradas)

    return {
        "formulario":        form_type,
        "codigo_formulario": form_code,
        "rnc_declarante":    rnc_decl,
        "periodo":           periodo_raw,
        "periodo_label":     periodo_label,
        "total_registros_archivo": total_reg,
        "filtro_suplidor":   rnc_suplidor,
        "cantidad_facturas": len(facturas_mostradas),
        "total_monto":       round(total_monto, 2),
        "total_itbis":       round(total_itbis, 2),
        "facturas":          facturas_mostradas,
    }

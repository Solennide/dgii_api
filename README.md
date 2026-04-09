# DGII 606 Parser API

API REST construida con **FastAPI** que:
- Lee archivos TXT del **Formato 606** descargados desde el portal de la DGII (República Dominicana)
- Detecta automáticamente el tipo de formulario (606, 607, 608, 609, 616)
- Devuelve las facturas como **JSON**
- Genera reportes **Excel (.xlsx)** con formato profesional
- Permite **filtrar por RNC de suplidor** y resaltar esas filas en amarillo

---

## Instalación

```bash
pip install -r requirements.txt
```

## Ejecutar la API

```bash
uvicorn main:app --reload --host 0.0.0.0 --port 8000
```

Documentación interactiva disponible en:
- Swagger UI: http://localhost:8000/docs
- ReDoc:      http://localhost:8000/redoc

---

## Endpoints

### `GET /`
Información general de la API.

---

### `POST /parse`
Parsea el archivo TXT y devuelve JSON.

**Form-data:**
| Campo | Tipo | Requerido | Descripción |
|-------|------|-----------|-------------|
| `file` | file | ✅ | Archivo .txt del 606 |
| `rnc_suplidor` | string | ❌ | Filtra solo este RNC |

**Ejemplo con curl (sin filtro):**
```bash
curl -X POST http://localhost:8000/parse \
  -F "file=@60648689177.txt"
```

**Ejemplo con filtro:**
```bash
curl -X POST http://localhost:8000/parse \
  -F "file=@60648689177.txt" \
  -F "rnc_suplidor=131340431"
```

**Respuesta JSON:**
```json
{
  "formulario": "Formato 606 — Gastos con NCF (Compras)",
  "codigo_formulario": "606",
  "rnc_declarante": "130799962",
  "periodo": "202311",
  "periodo_label": "Noviembre 2023",
  "total_registros_archivo": 62,
  "filtro_suplidor": null,
  "cantidad_facturas": 62,
  "total_monto": 1234567.89,
  "total_itbis": 222222.22,
  "facturas": [
    {
      "rnc_suplidor": "131970818",
      "tipo_identificacion": "RNC",
      "tipo_gasto": "Gastos por trabajos, suministros y servicios",
      "ncf": "B0100000022",
      "ncf_modificado": "",
      "fecha": "02/11/2023",
      "fecha_pago": "",
      "monto_servicios": 0.0,
      "monto_bienes": 0.0,
      "monto_total": 46822.05,
      "itbis": 8427.97,
      "forma_pago": "Cheque / Transferencia / Depósito",
      "es_suplidor_filtrado": false
    }
  ]
}
```

---

### `POST /excel`
Genera y descarga un archivo Excel.

**Form-data:**
| Campo | Tipo | Requerido | Descripción |
|-------|------|-----------|-------------|
| `file` | file | ✅ | Archivo .txt del 606 |
| `rnc_suplidor` | string | ❌ | Resalta este RNC en amarillo |

**Ejemplo sin filtro:**
```bash
curl -X POST http://localhost:8000/excel \
  -F "file=@60648689177.txt" \
  --output reporte.xlsx
```

**Ejemplo con filtro:**
```bash
curl -X POST http://localhost:8000/excel \
  -F "file=@60648689177.txt" \
  -F "rnc_suplidor=131340431" \
  --output reporte_filtrado.xlsx
```

El Excel generado contiene:
- **Hoja principal**: todas las facturas del período (o filtradas), con totales
- **Hoja "Resumen"**: estadísticas del período
- **Hoja "Suplidor XXXXXXX"** *(solo si se pasa filtro)*: únicamente las facturas de ese suplidor

---

## Formularios soportados

| Código | Descripción |
|--------|-------------|
| 606 | Gastos con NCF (Compras) |
| 607 | Ventas con NCF |
| 608 | Comprobantes anulados |
| 609 | Pagos al exterior |
| 616 | Retenciones del Estado |

---

## Estructura del proyecto

```
dgii_api/
├── main.py           # FastAPI app y endpoints
├── parser606.py      # Lógica de parseo del TXT
├── excel_builder.py  # Generador de Excel
├── requirements.txt
└── README.md
```

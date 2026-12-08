# informes-excel

**Convierte un CSV o Excel desordenado en un informe Excel profesional con un solo comando.**

![CI](https://github.com/aztraloth/informes-excel/actions/workflows/ci.yml/badge.svg)
![Licencia MIT](https://img.shields.io/badge/licencia-MIT-blue)
![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-blue)

```bash
informes demo
```

Eso genera datos de ejemplo (con el desorden típico de un export real) y un
`informe_demo.xlsx` con portada, KPIs, gráficos, detalle filtrable y una hoja
de calidad de datos.

![Resumen del informe](docs/resumen.png)

_Así queda la hoja de resumen. Más capturas: [portada](docs/portada.png) · [detalle](docs/detalle.png)._

---

## El problema

Cada mes alguien en la empresa hace lo mismo:

1. Exporta datos de tres sitios distintos.
2. Los pega en Excel.
3. Arregla fechas, importes con coma, espacios de más y duplicados.
4. Monta tablas y gráficos a mano.
5. Lo repite dentro de 30 días.

Esto automatiza los pasos 2 a 4. Tú solo ejecutas un comando.

## Instalación

```bash
pip install informes-excel
```

O desde el repositorio:

```bash
git clone https://github.com/aztraloth/informes-excel.git
cd informes-excel
python -m venv .venv
.venv\Scripts\activate        # Windows
# source .venv/bin/activate   # Linux / macOS
pip install -e ".[dev]"
```

## Uso

### Probar con datos de ejemplo

```bash
informes demo
```

### Con tus datos

```bash
cp config.example.toml mi_informe.toml
# edita mi_informe.toml
informes generar mi_informe.toml
```

### Solo comprobar la calidad de los datos, sin generar el Excel

```bash
informes validar mi_informe.toml
```

### Configuración mínima

```toml
[informe]
titulo = "Informe mensual de ventas"
empresa = "Mi Empresa S.L."
salida = "informe.xlsx"

[datos]
fuente = "data/ventas.csv"
separador = "auto"          # detecta ; , tabulador o |

[columnas]
fecha = "Fecha"
importe = "Total"           # obligatoria
cliente = "Cliente"
categoria = "Familia"
```

Solo `importe` es obligatorio. Cuantas más columnas mapees, más completo sale
el informe.

## Qué incluye el Excel

| Hoja | Contenido |
|---|---|
| **Portada** | Título, empresa, periodo, total y fecha de generación |
| **Resumen** | KPIs (total, líneas, ticket medio, clientes, unidades) y 4 gráficos |
| **Detalle** | Datos limpios en tabla con autofiltro, panel congelado y barras de datos |
| **Calidad de datos** | Filas descartadas, duplicados y valores que no se han podido interpretar |
| **Datos de gráficos** | Los totales que alimentan los gráficos, por si quieres auditarlos |

## Qué limpia automáticamente

| Caso real | Resultado |
|---|---|
| `1.234,56 €` | `1234.56` |
| `12/03/2025`, `2025-03-12`, `12-ene-2025` | fecha real de Excel |
| `"  ACME  "` / `"ACME"` | mismo cliente |
| Filas repetidas | eliminadas y contabilizadas |
| Importes `N/A` o vacíos | descartados y contabilizados |
| CSV con BOM, `;`, tabulador o barra vertical | detectado solo |

Nada se descarta en silencio: todo lo que se tira aparece en la hoja
**Calidad de datos**.

## Casos de uso

- Informe mensual de ventas o compras para dirección.
- Cierre de mes de una gestoría a partir del export del programa de facturación.
- Consolidar exportes de varias sedes o proveedores en un único Excel.
- Entregable rápido en un proyecto de consultoría de datos.

## Hoja de ruta

- [ ] Comparar dos periodos (mes actual vs. anterior) con variación %.
- [ ] Plantilla de Excel personalizable (`plantilla.xlsx`).
- [ ] Exportación a PDF.
- [ ] Conector directo a PostgreSQL / MySQL.
- [ ] Panel web opcional para equipos.

## ¿Lo quieres con tus datos?

Si prefieres que te lo deje funcionando con tus ficheros, tu formato y tus
informes concretos, [abre un issue](https://github.com/aztraloth/informes-excel/issues/new)
contando qué tienes y qué necesitas. Te respondo con una propuesta en 24 h.

## Licencia

MIT. Úsalo, modifícalo y véndelo; solo pido que mantengas el aviso de copyright.

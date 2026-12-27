# Repsol Electricidad — plugin luz

Plugin del extractor unificado del repo padre. Procesa facturas de electricidad de **Repsol**.

**Uso recomendado**: ejecutar `python3 extract_all.py` desde la raíz del repo (lee de `Inbound/` raíz, vuelca a `XLS/facturas_electricidad.xlsx`). Ver el [README raíz](../README.md).

**Uso aislado** (debug de este tipo solamente):

```bash
cd Repsol_Electricidad_Extractor/
python3 extract.py             # lee Inbound/ local, escribe XLS/facturas_repsol_electricidad.xlsx
python3 extract.py --rename    # además renombra in place (destructivo)
```

Las dependencias y el formato canónico de nombre están descritos en el README raíz.

Para los detalles de regex, dos layouts (A pre-marzo 2025 / B post-marzo 2025) y quirks OCR específicos, ver `CLAUDE.md`.

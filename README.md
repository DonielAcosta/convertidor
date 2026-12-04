# Convertidor PDF → Excel

Convierte estados de cuenta PDF (escaneados BDV u similares) a un **Excel (.xlsx)** con **todos los movimientos en una sola hoja**.

## Requisitos

```bash
pip3 install --user --break-system-packages -r requirements.txt
```

(Ya usan EasyOCR / PyMuPDF / openpyxl si los tienes instalados.)

## Vista web

```bash
cd ~/Documentos/convertidor
python3 app.py
```

Abre [http://127.0.0.1:5001](http://127.0.0.1:5001), arrastra el PDF del estado de cuenta BDV y descarga el Excel. La primera conversión tarda más porque carga el modelo de OCR.

## Uso por consola

```bash
cd ~/Documentos/convertidor
python3 convertir.py /ruta/al/estado.pdf
```

Salida por defecto: mismo nombre que el PDF con extensión `.xlsx`.

Con ruta de salida:

```bash
python3 convertir.py ~/Documentos/Enero.pdf -o ~/Documentos/Enero_movimientos.xlsx
```

## Columnas del Excel

| Columna | Contenido |
|---------|-----------|
| Fecha (día) | Día del movimiento |
| Serial | Serial BDV |
| Referencia | Descripción |
| Monto | Valor absoluto |
| Tipo | CREDITO / DEBITO |
| Débito | Monto si es débito |
| Crédito | Monto si es crédito |
| Saldo | Saldo después del movimiento |
| Página PDF | Página de origen |

Arriba de la tabla: titular, cuenta y periodo detectados por OCR.

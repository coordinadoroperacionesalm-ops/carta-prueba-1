# -*- coding: utf-8 -*-
"""
Generador de cartas de "Solicitud de inicio de operaciones" en Word (.docx)
----------------------------------------------------------------------------
Interfaz: consola (CLI)
Salida: Archivo .docx con el formato y la tabla de productos.

Uso:
  python generador_carta_solicitud.py
"""

from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from datetime import datetime
import locale

try:
    locale.setlocale(locale.LC_TIME, 'es_ES.UTF-8')
except Exception:
    try:
        locale.setlocale(locale.LC_TIME, 'es_ES')
    except Exception:
        pass

MESES = {
    1: 'enero', 2: 'febrero', 3: 'marzo', 4: 'abril', 5: 'mayo', 6: 'junio',
    7: 'julio', 8: 'agosto', 9: 'septiembre', 10: 'octubre', 11: 'noviembre', 12: 'diciembre'
}
DIAS = ['lunes','martes','miércoles','jueves','viernes','sábado','domingo']


def to_float_or_none(s: str):
    s = s.replace('.', '').replace(',', '.') if s else s
    try:
        return float(s)
    except Exception:
        return None


def formatear_cantidad(valor):
    if valor is None:
        return ''
    return f"{valor:,.2f}".replace(',', 'X').replace('.', ',').replace('X', '.')


def fecha_humana(d: datetime):
    return f"{d.day} de {MESES.get(d.month, d.strftime('%B'))} de {d.year}"


def dia_semana(d: datetime):
    return DIAS[d.weekday()]


def add_subject_table(doc: Document, asunto: str):
    table = doc.add_table(rows=1, cols=1)
    table.autofit = True
    cell = table.rows[0].cells[0]
    p = cell.paragraphs[0]
    run = p.add_run(f"Asunto: {asunto}")
    run.bold = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def add_products_table(doc: Document, filas):
    headers = [
        "Producto",
        "Cantidad por descargar (TM)",
        "Muelle",
        "Método de descarga",
        "Lugar de almacenaje",
    ]
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = 'Table Grid'
    hdr_cells = table.rows[0].cells
    for i, h in enumerate(headers):
        p = hdr_cells[i].paragraphs[0]
        run = p.add_run(h)
        run.bold = True

    for fila in filas:
        row = table.add_row().cells
        row[0].text = fila.get('producto', '')
        row[1].text = formatear_cantidad(fila.get('cantidad'))
        row[2].text = fila.get('muelle', '')
        row[3].text = fila.get('metodo', '')
        row[4].text = fila.get('almacenaje', '')


def prompt_default(pregunta: str, default: str) -> str:
    try:
        val = input(f"{pregunta} [{default}]: ").strip()
    except EOFError:
        return default
    return val if val else default


def main():
    print("\n=== Generador de Carta: Solicitud de inicio de operaciones ===\n")

    ciudad = prompt_default("Ciudad", "Acajutla")

    hoy = datetime.now()
    fecha_carta_default = fecha_humana(hoy)
    fecha_carta_str = prompt_default("Fecha de la carta (ej. 7 de marzo de 2026)", fecha_carta_default)

    destinatario_nombre = prompt_default("Nombre del destinatario", "Ing. Saúl Mejía")
    destinatario_cargo = prompt_default("Cargo del destinatario", "Jefe del Departamento de Operaciones")
    destinatario_entidad = prompt_default("Entidad/Organización del destinatario", "Unión portuaria del pacífico")

    asunto = prompt_default("Asunto", "Solicitud de inicio de operaciones")

    buque = prompt_default("Nombre del buque", "M/V BBC APOLLO")
    agencia = prompt_default("Agencia naviera", "CENTRANS INTERNATIONAL S.A DE C.V")
    llegada_texto = prompt_default(
        "Arribo (texto libre, ej. '4 de marzo de 2026 a las 13:00 horas')",
        "4 de marzo de 2026 a las 13:00 horas"
    )

    fecha_inicio_in = prompt_default("Fecha de inicio (DD/MM/AAAA)", hoy.strftime('%d/%m/%Y'))
    hora_inicio = prompt_default("Hora de inicio (HH:MM en 24h)", "20:00")

    try:
        d, m, y = fecha_inicio_in.split('/')
        dt_inicio = datetime(int(y), int(m), int(d))
        inicio_texto = f"{hora_inicio} horas, del {dia_semana(dt_inicio)} {dt_inicio.day} de {MESES.get(dt_inicio.month)} de {dt_inicio.year}"
    except Exception:
        inicio_texto = f"{hora_inicio} horas, del {fecha_inicio_in}"

    while True:
        try:
            n = int(prompt_default("¿Cuántas líneas de producto incluir?", "2"))
            break
        except Exception:
            print("Ingrese un número válido.")

    filas = []
    for i in range(1, n+1):
        print(f"\n— Producto #{i} —")
        prod = prompt_default("Producto", "Maíz amarillo" if i == 1 else "Harina de soya")
        cant_input = prompt_default("Cantidad (TM)", "15104.17" if i == 1 else "9891.76")
        cant = to_float_or_none(cant_input)
        muelle = prompt_default("Muelle", "B 3/4")
        metodo = prompt_default("Método de descarga", "Cuadrilla-UCA DIRECTO")
        almacen = prompt_default("Lugar de almacenaje", "ALMAPAC" if i == 1 else "ALMAPAC/BINES")
        filas.append({
            'producto': prod,
            'cantidad': cant,
            'muelle': muelle,
            'metodo': metodo,
            'almacenaje': almacen
        })

    firma_nombre = prompt_default("Nombre quien firma", "Ing. Gerardo Flores")
    firma_cargo = prompt_default("Cargo quien firma", "Coordinador de operaciones")
    firma_empresa = prompt_default("Empresa", "ALMAPAC S.A DE C.V")

    cc_default = "Jefe de sección de buques y muelles; Unidad de muelles; UEPA; Unidad de carga a granel; Delegado de Aduana, puerta dos de CEPA"
    cc_texto = prompt_default("C.c. (separar por ';')", cc_default)
    cc_list = [s.strip() for s in cc_texto.split(';') if s.strip()]

    doc = Document()

    style = doc.styles['Normal']
    font = style.font
    font.name = 'Calibri'
    font.size = Pt(11)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.add_run(f"{ciudad}, {fecha_carta_str}")

    doc.add_paragraph("")

    doc.add_paragraph(destinatario_nombre)
    doc.add_paragraph(destinatario_cargo)
    doc.add_paragraph(destinatario_entidad)

    doc.add_paragraph("")

    add_subject_table(doc, asunto)

    doc.add_paragraph("")

    p = doc.add_paragraph("Estimado Ingeniero Mejía: ")

    cuerpo = doc.add_paragraph("En nombre de nuestros clientes consignatarios, solicitamos que el barco ")
    cuerpo.add_run(buque).bold = True
    cuerpo.add_run(f" que arribó el {llegada_texto}, según agencia naviera {agencia}, ")
    cuerpo.add_run("inicie las operaciones de descarga de cereales a partir de las ").bold = True
    r = cuerpo.add_run(inicio_texto)
    r.bold = True
    r.underline = True
    cuerpo.add_run(".")

    doc.add_paragraph("La descarga se solicita se realice de la siguiente manera:")

    add_products_table(doc, filas)

    doc.add_paragraph("")
    doc.add_paragraph("Agradecemos de antemano su colaboración, quedo a sus apreciables órdenes.")

    doc.add_paragraph("\nAtentamente,")
    doc.add_paragraph(firma_nombre)
    doc.add_paragraph(firma_cargo)
    doc.add_paragraph(firma_empresa)

    if cc_list:
        doc.add_paragraph("C.c.:")
        for cc in cc_list:
            doc.add_paragraph(cc)

    fecha_tag = datetime.now().strftime('%Y%m%d')
    nombre_archivo = f"Solicitud_inicio_operaciones_{buque.replace('/', '_').replace(' ', '_')}_{fecha_tag}.docx"

    doc.save(nombre_archivo)
    print(f"\n✅ Carta generada: {nombre_archivo}")


if __name__ == '__main__':
    main()

import flet as ft
from backend.services.excel_services import guardar_registros
from datetime import date
import openpyxl
import os

archivo_excel = "datos_vulnerabilidad.xlsx"  

def form_page(page: ft.Page):
    page.title = "Registro de Población Vulnerable"
    page.scroll = "auto"

    # --- CAMPOS DEL FORMULARIO ---
    fecha = ft.TextField(label="Fecha", value=str(date.today()))
    numero_radicado = ft.TextField(label="Nº de Radicado")
    nombre_solicitante = ft.TextField(label="Nombre del solicitante")
    id_solicitante = ft.TextField(label="Identificación del solicitante")
    contacto_solicitante = ft.TextField(label="Contacto del solicitante")
    correo_solictante = ft.TextField(label="Correo solicitante")
    nombre_apoyo = ft.TextField(label="Nombre persona de apoyo")
    id_apoyo = ft.TextField(label="Identificación persona de apoyo")
    contacto_apoyo = ft.TextField(label="Contacto persona de apoyo")
    correo_apoyo = ft.TextField(label="Correo persona de apoyo")
    tipo_solicitud = ft.Dropdown(
        label="Tipo de solicitud",
        options=[
            ft.dropdown.Option("Discapacidad"),
            ft.dropdown.Option("Cuidador")
        ]
    )

    campos = [
        fecha, numero_radicado, nombre_solicitante, id_solicitante,
        contacto_solicitante, correo_solictante, nombre_apoyo, id_apoyo,
        contacto_apoyo, correo_apoyo, tipo_solicitud
    ]

    # --- FUNCIONES ---
    def limpiar_campos():
        for campo in campos:
            if isinstance(campo, ft.TextField):
                campo.value = ""
            elif isinstance(campo, ft.Dropdown):
                campo.value = None
        fecha.value = str(date.today())
        page.update()

    def guardar_click(e):
        datos = {
            "Fecha": fecha.value,
            "Nº Radicado": numero_radicado.value,
            "Nombre solicitante": nombre_solicitante.value,
            "ID solicitante": id_solicitante.value,
            "Contacto solicitante": contacto_solicitante.value,
            "Correo solicitante": correo_solictante.value,
            "Nombre apoyo": nombre_apoyo.value,
            "ID apoyo": id_apoyo.value,
            "Contacto apoyo": contacto_apoyo.value,
            "Correo apoyo": correo_apoyo.value,
            "Tipo solicitud": tipo_solicitud.value
        }
        guardar_registros(datos)
        page.snack_bar = ft.SnackBar(ft.Text("Registro guardado con éxito"), open=True)
        limpiar_campos()

    def editar_click(e):
        radicado = numero_radicado.value.strip()
        if not radicado:
            page.snack_bar = ft.SnackBar(ft.Text("Ingrese un número de radicado"), open=True)
            page.update()
            return

        if not os.path.exists(archivo_excel):
            page.snack_bar = ft.SnackBar(ft.Text("No se encontró el archivo Excel"), open=True)
            page.update()
            return

        wb = openpyxl.load_workbook(archivo_excel)
        ws = wb.active
        encontrado = False

        for fila in ws.iter_rows(min_row=2, values_only=True):
            if str(fila[1]) == radicado:
                fecha.value = str(fila[0])
                numero_radicado.value = str(fila[1])
                nombre_solicitante.value = str(fila[2])
                id_solicitante.value = str(fila[3])
                contacto_solicitante.value = str(fila[4])
                correo_solictante.value = str(fila[5])
                nombre_apoyo.value = str(fila[6])
                id_apoyo.value = str(fila[7])
                contacto_apoyo.value = str(fila[8])
                correo_apoyo.value = str(fila[9])
                tipo_solicitud.value = str(fila[10])
                encontrado = True
                break

        wb.close()

        if not encontrado:
            page.snack_bar = ft.SnackBar(ft.Text("No se encontró ese radicado"), open=True)

        page.update()

    def actualizar_click(e):
        radicado = numero_radicado.value.strip()
        if not radicado:
            page.snack_bar = ft.SnackBar(ft.Text("Ingrese un número de radicado"), open=True)
            page.update()
            return

        if not os.path.exists(archivo_excel):
            page.snack_bar = ft.SnackBar(ft.Text("No se encontró el archivo Excel"), open=True)
            page.update()
            return

        wb = openpyxl.load_workbook(archivo_excel)
        ws = wb.active
        actualizado = False

        for fila in ws.iter_rows(min_row=2):
            if str(fila[1].value) == radicado:
                fila[0].value = fecha.value
                fila[1].value = numero_radicado.value
                fila[2].value = nombre_solicitante.value
                fila[3].value = id_solicitante.value
                fila[4].value = contacto_solicitante.value
                fila[5].value = correo_solictante.value
                fila[6].value = nombre_apoyo.value
                fila[7].value = id_apoyo.value
                fila[8].value = contacto_apoyo.value
                fila[9].value = correo_apoyo.value
                fila[10].value = tipo_solicitud.value
                actualizado = True
                break

        wb.save(archivo_excel)
        wb.close()

        if actualizado:
            page.snack_bar = ft.SnackBar(ft.Text("Registro actualizado con éxito"), open=True)
            limpiar_campos()
        else:
            page.snack_bar = ft.SnackBar(ft.Text("No se encontró ese radicado"), open=True)

        page.update()

    def eliminar_click(e):
        radicado = numero_radicado.value.strip()
        if not radicado:
            page.snack_bar = ft.SnackBar(ft.Text("Ingrese un número de radicado"), open=True)
            page.update()
            return

        if not os.path.exists(archivo_excel):
            page.snack_bar = ft.SnackBar(ft.Text("No se encontró el archivo Excel"), open=True)
            page.update()
            return

        wb = openpyxl.load_workbook(archivo_excel)
        ws = wb.active
        eliminado = False

        for idx, fila in enumerate(ws.iter_rows(min_row=2), start=2):
            if str(fila[1].value) == radicado:
                ws.delete_rows(idx, 1)
                eliminado = True
                break

        wb.save(archivo_excel)
        wb.close()

        if eliminado:
            page.snack_bar = ft.SnackBar(ft.Text("Registro eliminado con éxito"), open=True)
            limpiar_campos()
        else:
            page.snack_bar = ft.SnackBar(ft.Text("No se encontró ese radicado"), open=True)

        page.update()

    # --- BOTONES ---
    btn_guardar = ft.ElevatedButton(text="Guardar", on_click=guardar_click)
    btn_editar = ft.ElevatedButton(text="Editar", on_click=editar_click, color="white", bgcolor="blue")
    btn_actualizar = ft.ElevatedButton(text="Actualizar", on_click=actualizar_click, color="white", bgcolor="orange")
    btn_eliminar = ft.ElevatedButton(text="Eliminar", on_click=eliminar_click, color="white", bgcolor="red")

    # --- LAYOUT ---
    page.add(
        fecha,
        numero_radicado,
        nombre_solicitante,
        id_solicitante,
        contacto_solicitante,
        correo_solictante,
        nombre_apoyo,
        id_apoyo,
        contacto_apoyo,
        correo_apoyo,
        tipo_solicitud,
        ft.Row([btn_guardar, btn_editar, btn_actualizar, btn_eliminar], spacing=10)
    )

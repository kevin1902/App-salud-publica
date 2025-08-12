import flet as ft
from .pages.form_page import form_page

def main(page: ft.Page):
    form_page(page)

ft.app(target=main)    
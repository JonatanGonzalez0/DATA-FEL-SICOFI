"""Punto de entrada FEL a SICOFI 7.0, sin efectos al importar."""
def main():
    import tkinter as tk
    from fel_catalog import nomenclatura
    from fel_ui import launch
    from fel_converters import excel_dialog, sales_dialog
    root = tk.Tk()
    launch(root, nomenclatura, lambda: excel_dialog(root), lambda: sales_dialog(root))

if __name__ == '__main__':
    main()

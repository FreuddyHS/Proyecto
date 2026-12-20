import tkinter as tk
from tkinter import filedialog, messagebox
from openpyxl import load_workbook

# --- Variables globales ---
wb = None
ruta_archivo = None
hoja_actual = None

# --- Abrir archivo ---
def abrir_archivo():
    global wb, ruta_archivo, hoja_actual
    ruta = filedialog.askopenfilename(
        title="Selecciona un archivo Excel",
        filetypes=[("Excel", "*.xlsx *.xlsm")]
    )
    if not ruta:
        return
    try:
        wb = load_workbook(ruta, data_only=False)
        ruta_archivo = ruta
        lbl_ruta.config(text=f"Archivo: {ruta}")
        cargar_hojas()
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo abrir el archivo:\n{e}")

# --- Cargar lista de hojas ---
def cargar_hojas():
    lst_hojas.delete(0, tk.END)
    for nombre in wb.sheetnames:
        lst_hojas.insert(tk.END, nombre)
    if wb.sheetnames:
        lst_hojas.selection_set(0)
        seleccionar_hoja()

# --- Seleccionar hoja ---
def seleccionar_hoja(event=None):
    global hoja_actual
    sel = lst_hojas.curselection()
    if not sel:
        return
    nombre = lst_hojas.get(sel[0])
    hoja_actual = wb[nombre]
    lbl_hoja.config(text=f"Hoja actual: {nombre}")
    actualizar_info_celdas()

# --- Mostrar info de celdas ---
def actualizar_info_celdas():
    if hoja_actual is None:
        return
    total_filas = hoja_actual.max_row
    con_datos = sum(
        1 for fila in hoja_actual.iter_rows()
        for celda in fila if celda.value is not None
    )
    lbl_info.config(
        text=f"Filas totales: {total_filas}  |  Celdas con datos: {con_datos}"
    )

# --- ELIMINAR filas físicamente ---
def borrar_filas():
    if hoja_actual is None:
        messagebox.showwarning("Aviso", "Primero abre un archivo y selecciona una hoja.")
        return
    desde = entry_desde.get().strip()
    hasta = entry_hasta.get().strip()
    if not desde or not hasta:
        messagebox.showwarning("Aviso", "Debes escribir los dos números de fila.")
        return
    try:
        f1 = int(desde)
        f2 = int(hasta)
        if f1 < 1 or f2 < 1:
            raise ValueError("Las filas deben ser números mayores a 0.")
        if f1 > f2:
            f1, f2 = f2, f1
    except ValueError as e:
        messagebox.showerror("Error", f"Fila inválida: {e}")
        return

    max_fila = hoja_actual.max_row
    if f1 > max_fila:
        messagebox.showwarning("Aviso",
            f"La hoja solo tiene {max_fila} filas. No hay nada que eliminar.")
        return
    if f2 > max_fila:
        f2 = max_fila

    cantidad = f2 - f1 + 1
    
    # Confirmación antes de eliminar
    respuesta = messagebox.askyesno(
        "Confirmar eliminación",
        f"Se eliminarán físicamente las filas {f1} a {f2} ({cantidad} filas).\n\n"
        f"Las filas de abajo subirán automáticamente.\n"
        f"Las fórmulas se ajustarán a las nuevas posiciones.\n\n"
        "¿Continuar?"
    )
    if not respuesta:
        return

    # ELIMINAR filas físicamente
    hoja_actual.delete_rows(f1, cantidad)

    actualizar_info_celdas()
    messagebox.showinfo("Listo",
        f"Se eliminaron {cantidad} filas (de la {f1} a la {f2}).\n"
        f"Las filas de abajo subieron automáticamente.")

# --- Guardar ---
def guardar():
    if wb is None:
        return
    try:
        wb.save(ruta_archivo)
        messagebox.showinfo("Guardado", "Archivo guardado correctamente.")
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo guardar:\n{e}")

def guardar_como():
    if wb is None:
        return
    ruta = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        filetypes=[("Excel", "*.xlsx")]
    )
    if not ruta:
        return
    try:
        wb.save(ruta)
        messagebox.showinfo("Guardado", f"Guardado en:\n{ruta}")
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo guardar:\n{e}")

# --- Interfaz ---
ventana = tk.Tk()
ventana.title("Eliminador de filas - Excel")
ventana.geometry("520x420")

# Frame superior
frame_top = tk.Frame(ventana)
frame_top.pack(fill="x", padx=10, pady=5)

btn_abrir = tk.Button(frame_top, text="📂 Abrir Excel", command=abrir_archivo)
btn_abrir.pack(side="left")

lbl_ruta = tk.Label(frame_top, text="Archivo: (ninguno)", fg="gray")
lbl_ruta.pack(side="left", padx=10)

# Frame hojas
frame_hojas = tk.Frame(ventana)
frame_hojas.pack(fill="x", padx=10, pady=5)

tk.Label(frame_hojas, text="Hojas del archivo (clic para cambiar):").pack(anchor="w")
lst_hojas = tk.Listbox(frame_hojas, height=6)
lst_hojas.pack(fill="x")
lst_hojas.bind("<<ListboxSelect>>", seleccionar_hoja)

lbl_hoja = tk.Label(ventana, text="Hoja actual: (ninguna)", fg="blue",
                    font=("Arial", 10, "bold"))
lbl_hoja.pack(anchor="w", padx=10)

lbl_info = tk.Label(ventana, text="Filas totales: -  |  Celdas con datos: -",
                    fg="darkgreen")
lbl_info.pack(anchor="w", padx=10, pady=5)

# Frame eliminar filas
frame_borrar = tk.LabelFrame(ventana, text="ELIMINAR filas físicamente",
                             padx=10, pady=10)
frame_borrar.pack(fill="x", padx=10, pady=10)

tk.Label(frame_borrar, text="Desde fila:").grid(row=0, column=0, sticky="w")
entry_desde = tk.Entry(frame_borrar, width=10)
entry_desde.grid(row=0, column=1, padx=5)
entry_desde.insert(0, "1")

tk.Label(frame_borrar, text="Hasta fila:").grid(row=0, column=2, sticky="w")
entry_hasta = tk.Entry(frame_borrar, width=10)
entry_hasta.grid(row=0, column=3, padx=5)
entry_hasta.insert(0, "10")

btn_borrar = tk.Button(frame_borrar, text="🗑️ Eliminar filas", command=borrar_filas,
                       bg="#ff6b6b", fg="white", font=("Arial", 10, "bold"))
btn_borrar.grid(row=0, column=4, padx=10)

# Frame guardar
frame_guardar = tk.Frame(ventana)
frame_guardar.pack(fill="x", padx=10, pady=10)

btn_guardar = tk.Button(frame_guardar, text="💾 Guardar", command=guardar,
                        bg="#4CAF50", fg="white", font=("Arial", 10, "bold"))
btn_guardar.pack(side="left", padx=5)

btn_guardar_como = tk.Button(frame_guardar, text="💾 Guardar como...",
                             command=guardar_como)
btn_guardar_como.pack(side="left", padx=5)

ventana.mainloop()
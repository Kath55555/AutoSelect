import os
import re
import unicodedata
import pdfplumber
import docx
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk


# ================== FUNCIONES DE APOYO ==================

def limpiar_texto(texto):
    """Limpia texto eliminando acentos, saltos y caracteres invisibles."""
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    texto = texto.replace("\xa0", " ").replace("\t", " ")
    texto = re.sub(r"\s+", " ", texto)  # unifica saltos y espacios
    return texto.strip()


def extraer_texto_docx(ruta_docx):
    """Extrae texto plano de un archivo DOCX."""
    texto = ""
    try:
        doc = docx.Document(ruta_docx)
        for p in doc.paragraphs:
            texto += p.text + "\n"
    except Exception as e:
        print(f"Error leyendo DOCX: {e}")
    return texto


def extraer_texto_pdf(ruta_pdf):
    """Extrae texto plano de un PDF."""
    texto = ""
    try:
        with pdfplumber.open(ruta_pdf) as pdf:
            for page in pdf.pages:
                contenido = page.extract_text()
                if contenido:
                    texto += contenido + "\n"
    except Exception as e:
        print(f"Error leyendo PDF: {e}")
    return texto


def extraer_campos_estructurados(texto):
    """Extrae nombre, correo, teléfono y campos básicos, incluso si están en la misma línea."""
    datos = {
        "nombre": "No identificado",
        "correo": "No encontrado",
        "telefono": "No encontrado",
        "profesion": "",
        "experiencia": "",
        "lenguajes": "",
        "distrito": ""
    }

    texto_limpio = limpiar_texto(texto).lower()

    # Buscar teléfono (nueve dígitos)
    tel_match = re.search(r"\b9\d{8}\b", texto_limpio)
    if tel_match:
        datos["telefono"] = tel_match.group()

    # Buscar correo
    correo_match = re.search(r"[\w\.-]+@[\w\.-]+\.\w+", texto_limpio)
    if correo_match:
        datos["correo"] = correo_match.group()

    # --- NOMBRE: detecta hasta antes de otra etiqueta ---
    nombre_match = re.search(r"(nombre|name)\s*[:\-]?\s*([a-záéíóúñ\s]+?)(?=\s*(profesion|correo|email|telefono|lenguaje|distrito|$))", texto_limpio)
    if nombre_match:
        nombre_extraido = nombre_match.group(2).strip()
        datos["nombre"] = " ".join([p.capitalize() for p in nombre_extraido.split()])
    else:
        # Si no tiene etiqueta, intenta deducir por formato
        posible_nombre = re.findall(r"\b([A-ZÁÉÍÓÚÑ][a-záéíóúñ]+(?:\s+[A-ZÁÉÍÓÚÑ][a-záéíóúñ]+)+)\b", texto)
        if posible_nombre:
            datos["nombre"] = posible_nombre[0].strip()

    # Profesión, experiencia, lenguajes, distrito
    profesion_match = re.search(r"(profesion|ocupacion|cargo)\s*[:\-]?\s*([a-záéíóúñ\s]+?)(?=\s*(correo|email|telefono|lenguaje|distrito|$))", texto_limpio)
    if profesion_match:
        datos["profesion"] = profesion_match.group(2).strip()

    exp_match = re.search(r"(experiencia)\s*[:\-]?\s*([a-z0-9áéíóúñ\s]+?)(?=\s*(lenguaje|distrito|correo|telefono|$))", texto_limpio)
    if exp_match:
        datos["experiencia"] = exp_match.group(2).strip()

    leng_match = re.search(r"(lenguaje|lenguajes|programacion)\s*[:\-]?\s*([a-záéíóúñ,\/\s]+?)(?=\s*(distrito|correo|telefono|$))", texto_limpio)
    if leng_match:
        datos["lenguajes"] = leng_match.group(2).strip()

    distrito_match = re.search(r"(distrito|ubicacion|zona)\s*[:\-]?\s*([a-záéíóúñ\s]+)", texto_limpio)
    if distrito_match:
        datos["distrito"] = distrito_match.group(2).strip()

    return datos


def analizar_cv(ruta, criterios):
    """Analiza si un CV cumple los criterios dados."""
    if ruta.lower().endswith(".pdf"):
        texto = extraer_texto_pdf(ruta)
    else:
        texto = extraer_texto_docx(ruta)

    texto_limpio = limpiar_texto(texto)
    datos = extraer_campos_estructurados(texto)

    cumple = True
    for clave, valor in criterios.items():
        if valor["activo"] and valor["texto"].strip():
            subvalores = [limpiar_texto(v.lower()) for v in valor["texto"].split(",") if v.strip()]
            campo = limpiar_texto(datos.get(clave, "").lower())
            if not any(v in campo or v in texto_limpio.lower() for v in subvalores):
                cumple = False
                break

    datos["Cumple"] = "Sí" if cumple else "No"
    return datos


# ================== INTERFAZ ==================

def procesar_cvs():
    global last_df
    carpeta = ruta_carpeta.get()
    if not carpeta or not os.path.exists(carpeta):
        messagebox.showerror("Error", "Selecciona una carpeta válida.")
        return

    criterios = {
        "profesion": {"activo": chk_profesion_var.get(), "texto": entry_profesion.get()},
        "experiencia": {"activo": chk_experiencia_var.get(), "texto": entry_experiencia.get()},
        "lenguajes": {"activo": chk_lenguaje_var.get(), "texto": entry_lenguaje.get()},
        "distrito": {"activo": chk_distrito_var.get(), "texto": entry_distrito.get()}
    }

    resultados = []
    archivos = [f for f in os.listdir(carpeta) if f.lower().endswith((".pdf", ".docx"))]
    if not archivos:
        messagebox.showinfo("Info", "No se encontraron archivos PDF/DOCX.")
        return

    for archivo in archivos:
        ruta_archivo = os.path.join(carpeta, archivo)
        resultado = analizar_cv(ruta_archivo, criterios)
        resultados.append(resultado)

    df = pd.DataFrame(resultados)
    df_aptos = df[df["Cumple"] == "Sí"]
    last_df = df_aptos

    # Limpiar tabla
    for fila in tree.get_children():
        tree.delete(fila)

    # Llenar tabla solo con aptos
    for _, fila in df_aptos.iterrows():
        tree.insert("", "end", values=(fila["nombre"], fila["correo"], fila["telefono"]))

    lbl_resumen.config(text=f"Procesados: {len(df)} | Aptos: {len(df_aptos)}")


def seleccionar_carpeta():
    ruta = filedialog.askdirectory(title="Selecciona la carpeta de CVs")
    if ruta:
        ruta_carpeta.set(ruta)


def exportar_excel():
    global last_df
    if last_df is None or last_df.empty:
        messagebox.showwarning("Nada para exportar", "No hay candidatos aptos para exportar.")
        return

    ruta_guardado = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                                 filetypes=[("Excel files", "*.xlsx")],
                                                 title="Guardar reporte como")
    if not ruta_guardado:
        return

    try:
        last_df.to_excel(ruta_guardado, index=False)
        messagebox.showinfo("Exportado", f"Reporte guardado correctamente:\n{ruta_guardado}")
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo guardar el archivo:\n{e}")


# ================== UI ==================

root = tk.Tk()
root.title("AutoRecruiter - Versión 8 (Optimizada)")
root.geometry("980x700")
root.configure(bg="#f5f5f5")

ruta_carpeta = tk.StringVar()

frame_input = tk.Frame(root, bg="#f5f5f5")
frame_input.pack(pady=10, padx=10, anchor="w")

tk.Label(frame_input, text="Carpeta de CVs:", bg="#f5f5f5").grid(row=0, column=0, sticky="w")
tk.Entry(frame_input, textvariable=ruta_carpeta, width=70).grid(row=0, column=1, padx=5)
tk.Button(frame_input, text="Buscar carpeta", command=seleccionar_carpeta).grid(row=0, column=2, padx=5)

criterios_frame = tk.Frame(root, bg="#f5f5f5")
criterios_frame.pack(padx=20, pady=10, anchor="w")

chk_profesion_var = tk.BooleanVar(value=True)
chk_experiencia_var = tk.BooleanVar(value=True)
chk_lenguaje_var = tk.BooleanVar(value=True)
chk_distrito_var = tk.BooleanVar(value=True)

tk.Checkbutton(criterios_frame, text="Profesión", variable=chk_profesion_var, bg="#f5f5f5").grid(row=0, column=0, sticky="w")
entry_profesion = tk.Entry(criterios_frame, width=40)
entry_profesion.grid(row=0, column=1, padx=10)

tk.Checkbutton(criterios_frame, text="Experiencia", variable=chk_experiencia_var, bg="#f5f5f5").grid(row=1, column=0, sticky="w")
entry_experiencia = tk.Entry(criterios_frame, width=40)
entry_experiencia.grid(row=1, column=1, padx=10)

tk.Checkbutton(criterios_frame, text="Lenguajes", variable=chk_lenguaje_var, bg="#f5f5f5").grid(row=2, column=0, sticky="w")
entry_lenguaje = tk.Entry(criterios_frame, width=40)
entry_lenguaje.grid(row=2, column=1, padx=10)

tk.Checkbutton(criterios_frame, text="Distrito", variable=chk_distrito_var, bg="#f5f5f5").grid(row=3, column=0, sticky="w")
entry_distrito = tk.Entry(criterios_frame, width=40)
entry_distrito.grid(row=3, column=1, padx=10)

btn_frame = tk.Frame(root, bg="#f5f5f5")
btn_frame.pack(pady=8)
tk.Button(btn_frame, text="Procesar CVs", command=procesar_cvs, bg="#0077b6", fg="white", font=("Arial", 11, "bold")).pack(side="left", padx=6)
tk.Button(btn_frame, text="Exportar Excel", command=exportar_excel, bg="#2a9d8f", fg="white", font=("Arial", 11, "bold")).pack(side="left", padx=6)

cols = ("Nombre", "Correo", "Teléfono")
tree = ttk.Treeview(root, columns=cols, show="headings", height=18)
for col in cols:
    tree.heading(col, text=col)
    tree.column(col, width=300)
tree.pack(pady=10, padx=10, fill="both", expand=True)

lbl_resumen = tk.Label(root, text="Procesados: 0 | Aptos: 0", bg="#f5f5f5", font=("Arial", 11, "bold"))
lbl_resumen.pack(pady=8)

root.mainloop()

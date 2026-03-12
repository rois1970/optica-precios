import streamlit as st
import pandas as pd
import os
import base64
import qrcode
from io import BytesIO
from fpdf import FPDF
from PIL import Image

# 1. CONFIGURACIÓN E INICIALIZACIÓN
st.set_page_config(page_title="Óptica Premium - Sistema", layout="centered")

DB_FILE = "base_datos_optica.xlsx"
CATEGORIAS = ["Anteojos de Sol", "Anteojos Recetados",
              "Clip-on", "Anteojos para Niños"]

# Cargar datos desde el archivo Excel local para que persistan entre dispositivos


def cargar_datos():
    if os.path.exists(DB_FILE):
        dicc = {}
        for cat in CATEGORIAS:
            try:
                dicc[cat] = pd.read_excel(DB_FILE, sheet_name=cat)
            except:
                dicc[cat] = pd.DataFrame(columns=["productos", "precio"])
        return dicc
    return {cat: pd.DataFrame(columns=["productos", "precio"]) for cat in CATEGORIAS}


def guardar_datos():
    with pd.ExcelWriter(DB_FILE, engine='openpyxl') as writer:
        for cat in CATEGORIAS:
            st.session_state.db[cat].to_excel(
                writer, sheet_name=cat, index=False)


if 'db' not in st.session_state:
    st.session_state.db = cargar_datos()

# Usuarios: El Admin General puede crear más
if 'usuarios' not in st.session_state:
    st.session_state.usuarios = {"admin": "maestra2024"}

# 2. ESTILO VISUAL (FONDO MEJORADO Y LETRAS NÍTIDAS)


def aplicar_interfaz(nombre_logo):
    if os.path.exists(nombre_logo):
        with open(nombre_logo, "rb") as f:
            data = f.read()
        b64 = base64.b64encode(data).decode()
        st.markdown(f"""
        <style>
        .stApp {{
            background-image: linear-gradient(rgba(255, 255, 255, 0.88), rgba(255, 255, 255, 0.88)), 
                              url("data:image/png;base64,{b64}");
            background-size: 450px;
            background-attachment: fixed;
        }}
        .main .block-container {{
            background-color: white;
            padding: 2.5rem !important;
            border-radius: 25px;
            box-shadow: 0 12px 40px rgba(0,0,0,0.12);
        }}
        h1, h2, h3, p, label, span {{
            color: #0F172A !important;
            font-weight: 700 !important;
        }}
        .precio-card {{
            background: #F1F5F9;
            padding: 20px;
            border-radius: 18px;
            border-left: 6px solid #1E293B;
            margin-bottom: 15px;
            text-align: center;
        }}
        .precio-tag {{
            background-color: #1E293B;
            color: white !important;
            padding: 10px 30px;
            border-radius: 12px;
            font-size: 28px;
            display: inline-block;
            margin-top: 10px;
        }}
        </style>
        """, unsafe_allow_html=True)
        st.image(nombre_logo, width=150)


aplicar_interfaz("logo.png")

# 3. BUSCADOR (VISTA PARA TODOS)
st.markdown("<h1 style='text-align: center;'>🔍 Consultar Precio</h1>",
            unsafe_allow_html=True)
cat_sel = st.selectbox("Categoría de Producto", CATEGORIAS)
busqueda = st.text_input("¿Qué modelo busca?", placeholder="Escriba aquí...")

if busqueda:
    df_cat = st.session_state.db[cat_sel]
    if not df_cat.empty:
        # Busqueda inteligente
        encontrados = df_cat[df_cat['productos'].astype(
            str).str.contains(busqueda, case=False, na=False)]
        if not encontrados.empty:
            for _, row in encontrados.iterrows():
                st.markdown(f"""
                <div class="precio-card">
                    <h3 style='margin:0;'>{row['productos']}</h3>
                    <div class="precio-tag">$ {row['precio']:,.0f}</div>
                </div>
                """, unsafe_allow_html=True)
        else:
            st.error("Producto no registrado.")
    else:
        st.info("No hay datos en esta categoría.")

# 4. PANEL LATERAL DE GESTIÓN
with st.sidebar:
    st.header("🔐 Área Restringida")
    entrar = st.toggle("Acceso Personal")

    if entrar:
        rol = st.radio(
            "Jerarquía:", ["Administrador", "Administrador General"])

        # --- ADMINISTRADOR GENERAL: CREA USUARIOS Y QR ---
        if rol == "Administrador General":
            clave_m = st.text_input("Clave Maestra", type="password")
            if clave_m == "maestra2024":
                st.success("Modo Maestro Activo")
                st.markdown("---")
                new_user = st.text_input("Nombre del nuevo Admin")
                new_pin = st.text_input("PIN para el nuevo Admin")

                if st.button("Generar Acceso QR"):
                    if new_user and new_pin:
                        st.session_state.usuarios[new_user] = new_pin
                        # Crear QR con el PIN
                        qr_data = f"Usuario: {new_user} | PIN: {new_pin}"
                        img_qr = qrcode.make(qr_data)
                        buf = BytesIO()
                        img_qr.save(buf, format="PNG")
                        st.image(buf.getvalue(), caption=f"QR para {new_user}")
                        st.write("Entregue este QR al usuario para su ingreso.")

        # --- ADMINISTRADOR: CARGA EXCEL Y PDF ---
        elif rol == "Administrador":
            user_id = st.text_input("Usuario")
            user_pin = st.text_input("PIN", type="password")

            if user_id in st.session_state.usuarios and st.session_state.usuarios[user_id] == user_pin:
                st.success(f"Bienvenido, {user_id}")

                up_file = st.file_uploader(
                    "Cargar Excel (Columnas: Producto y Precio)", type=['xlsx'])
                if up_file:
                    try:
                        temp_df = pd.read_excel(up_file)
                        # Fuerza bruta para detectar columnas
                        cols = [str(c).lower() for c in temp_df.columns]
                        p_idx = next(
                            (i for i, c in enumerate(cols) if 'prod' in c), None)
                        v_idx = next((i for i, c in enumerate(
                            cols) if 'pre' in c or 'costo' in c), None)

                        if p_idx is not None and v_idx is not None:
                            df_final = temp_df.iloc[:, [p_idx, v_idx]]
                            df_final.columns = ['productos', 'precio']
                            df_final = df_final.dropna()
                            st.session_state.db[cat_sel] = df_final
                            guardar_datos()  # Se guarda físicamente en la PC
                            st.success("¡Datos guardados permanentemente!")
                            st.rerun()
                        else:
                            st.error("Error en las columnas del Excel.")
                    except Exception as e:
                        st.error(f"Error al leer: {e}")

                if st.button("📄 Exportar Lista a PDF"):
                    pdf = FPDF()
                    pdf.add_page()
                    pdf.set_font("Arial", 'B', 16)
                    pdf.cell(190, 10, "LISTA DE PRECIOS OFICIAL",
                             ln=True, align='C')
                    for c in CATEGORIAS:
                        pdf.ln(5)
                        pdf.set_font("Arial", 'B', 12)
                        pdf.cell(190, 10, f"CATEGORIA: {c}", ln=True)
                        pdf.set_font("Arial", '', 10)
                        for _, r in st.session_state.db[c].iterrows():
                            pdf.cell(140, 7, str(r['productos']), border=1)
                            pdf.cell(
                                50, 7, f"$ {r['precio']}", border=1, ln=True)
                    pdf.output("Lista_Optica.pdf")
                    st.success("PDF generado con éxito.")
            elif user_id:
                st.error("Credenciales inválidas.")

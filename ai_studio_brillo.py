import streamlit as st
import pandas as pd
import os
import json
from datetime import date, datetime
from io import BytesIO
import xlsxwriter
import pytz

# --- CONSTANTES DE ARCHIVOS ---
USERS_FILE = "usuarios.json"
DATA_FILE = "registro_consumo.xlsx"

# ==== NUEVO TEMA ESTÉTICO "PLATA PULIDA" ====
st.markdown("""
    <style>
    /* Importar fuentes profesionales desde Google Fonts */
    @import url('https://fonts.googleapis.com/css2?family=Roboto+Slab:wght@700&family=Lato:wght@400;700&display=swap');

    /* Fondo principal y fuente base */
    .stApp {
        background-color: #F2F3F4; /* NUEVO: Fondo plata brillante */
        color: #212529; /* TEXTO: Oscuro para máximo contraste */
        font-family: 'Lato', sans-serif;
    }

    /* Cabeceras con fuente industrial y color oro */
    h1, h2, h3 {
        font-family: 'Roboto Slab', serif;
        color: #DAA520 !important;
    }
    
    /* CORRECCIÓN CRÍTICA: Asegurar que TODAS las etiquetas sean oscuras */
    label, .stRadio label, .stCheckbox label, .stTextInput label, .stNumberInput label, .stDateInput label {
        color: #212529 !important; /* TEXTO: Oscuro para máximo contraste */
        font-weight: 700;
    }

    /* Estilo para todos los campos de entrada */
    input, textarea, .stNumberInput input, .stTextInput input, .stDateInput input {
        border-radius: 8px !important;
        border: 2px solid #DAA520 !important;
        background-color: #FFFFFF !important; /* Fondo blanco para widgets */
        color: #212529 !important; /* Texto oscuro */
    }

    /* Contenedores de radio y checkbox */
    .stRadio, .stCheckbox {
        background-color: #FFFFFF !important; /* Fondo blanco */
        border: 1px solid #D5D8DC !important; /* Borde plateado sutil */
        border-radius: 8px;
        padding: 0.8em;
    }

    /* Botón Principal (Guardar, etc.) */
    button[kind="primary"] {
        background-color: #DAA520 !important;
        color: #212529 !important;
        border: none;
        border-radius: 6px;
        font-weight: bold;
        transition: all 0.2s ease-in-out;
    }
    button[kind="primary"]:hover {
        background-color: #FFC107 !important;
        box-shadow: 0 0 10px #FFC107;
    }

    /* Botón Secundario (Cancelar, etc.) */
    button[kind="secondary"] {
        background-color: #ADB5BD !important; /* Gris medio */
        color: #212529 !important;
        border-radius: 6px;
    }

    /* DataFrames */
    .stDataFrame {
        border: 2px solid #DAA520;
        border-radius: 10px;
        padding: 5px;
        background-color: #FFFFFF;
    }
    .stDataFrame, .stDataFrame table, .stDataFrame th, .stDataFrame td {
        color: #212529; /* Texto oscuro para la tabla */
    }
    
    </style>
""", unsafe_allow_html=True)


# --- FUNCIONES DE USUARIO ---
def cargar_usuarios():
    if os.path.exists(USERS_FILE):
        with open(USERS_FILE, "r") as f:
            return json.load(f)
    else:
        return {"admin": {"password": "1234", "role": "admin"}}

def guardar_usuarios(users):
    with open(USERS_FILE, "w") as f:
        json.dump(users, f, indent=4)

def registrar_usuario(usuarios):
    st.subheader("🧾 Registro de nuevo usuario")
    with st.form("registro_form"):
        nuevo_user = st.text_input("Nuevo nombre de usuario")
        nueva_pass = st.text_input("Nueva contraseña", type="password")
        submitted = st.form_submit_button("Registrar usuario")
        if submitted:
            if not nuevo_user or not nueva_pass:
                st.warning("❗ Debes completar ambos campos.")
            elif nuevo_user in usuarios:
                st.warning("⚠️ Ese nombre de usuario ya existe.")
            else:
                usuarios[nuevo_user] = {"password": nueva_pass, "role": "usuario"}
                guardar_usuarios(usuarios)
                st.success(f"✅ Usuario '{nuevo_user}' registrado con éxito.")
                st.rerun()

def cambiar_contrasenas_admin(usuarios):
    st.subheader("🔑 Cambiar contraseñas de usuarios")
    usuario_a_cambiar = st.selectbox("Selecciona un usuario", options=list(usuarios.keys()))
    with st.form(f"form_cambio_{usuario_a_cambiar}"):
        nueva_pass = st.text_input(f"Nueva contraseña para '{usuario_a_cambiar}'", type="password", key=f"pass_{usuario_a_cambiar}")
        submitted = st.form_submit_button(f"Actualizar '{usuario_a_cambiar}'")
        if submitted:
            if not nueva_pass:
                st.warning("❗ La contraseña no puede estar vacía.")
            else:
                usuarios[usuario_a_cambiar]["password"] = nueva_pass
                guardar_usuarios(usuarios)
                st.success(f"✅ Contraseña de '{usuario_a_cambiar}' actualizada.")
                st.rerun()

def eliminar_usuario(usuarios):
    st.subheader("🗑️ Eliminar usuario")
    usuarios_eliminables = [user for user in usuarios if user != 'admin']
    if not usuarios_eliminables:
        st.info("No hay usuarios que se puedan eliminar.")
        return
    usuario_a_eliminar = st.selectbox("Selecciona un usuario para eliminar", options=usuarios_eliminables)
    if st.button(f"Eliminar usuario '{usuario_a_eliminar}'"):
        st.session_state['usuario_a_eliminar'] = usuario_a_eliminar
    if 'usuario_a_eliminar' in st.session_state:
        st.warning(f"**⚠️ ¿Estás seguro de que quieres eliminar a '{st.session_state['usuario_a_eliminar']}'?** Esta acción es irreversible.")
        col_confirm, col_cancel = st.columns(2)
        if col_confirm.button("✅ Sí, eliminar definitivamente"):
            user_to_del = st.session_state.pop('usuario_a_eliminar')
            del usuarios[user_to_del]
            guardar_usuarios(usuarios)
            st.success(f"Usuario '{user_to_del}' eliminado correctamente.")
            st.rerun()
        if col_cancel.button("❌ No, cancelar"):
            del st.session_state['usuario_a_eliminar']
            st.rerun()

def login(usuarios):
    st.title("Control de Consumo Minero")
    col1, col2, col3 = st.columns([1, 1.5, 1])
    with col2:
        with st.container():
            st.header("🔐 Ingreso de Usuario")
            username = st.text_input("Usuario", key="login_user")
            password = st.text_input("Contraseña", type="password", key="login_pass")
            if st.button("Ingresar", use_container_width=True, type="primary"):
                user_data = usuarios.get(username)
                if user_data and user_data["password"] == password:
                    st.session_state["logged_in"] = True
                    st.session_state["user"] = username
                    st.session_state["role"] = user_data["role"]
                    st.rerun()
                else:
                    st.error("❌ Usuario o contraseña incorrectos")

def boton_salir():
    if st.sidebar.button("🚪 Salir"):
        for key in st.session_state.keys():
            del st.session_state[key]
        st.rerun()

# --- FUNCIONES DE DATOS ---
def guardar_datos(data):
    df_nuevo = pd.DataFrame([data])
    if os.path.exists(DATA_FILE):
        try:
            df_existente = pd.read_excel(DATA_FILE)
            df = pd.concat([df_existente, df_nuevo], ignore_index=True)
        except Exception as e:
            st.error(f"Error al leer el archivo Excel existente: {e}")
            st.info("Se creará un nuevo archivo a partir de estos datos.")
            df = df_nuevo
    else:
        df = df_nuevo
    columnas_finales = [
        "Fecha", "Lugar", "Mina", "Maestro", "Guardia", "Nombre_labor", "Fulminantes_Unid", "Dinamita_Unid",
        "Emulnor_Unid", "Mecha_m", "Nitrato_kg", "Petroleo_GL", "Usos_petroleo",
        "Observaciones", "Usuario", "Fecha_registro", "Hora_registro"
    ]
    for col in columnas_finales:
        if col not in df.columns:
            df[col] = pd.NA
    df = df[columnas_finales]
    df.to_excel(DATA_FILE, index=False)

def highlight_rows(row):
    obs = str(row['Observaciones']).upper()
    style = [''] * len(row)
    if "STOCK INICIAL" in obs:
        style = ['color: #2E86C1'] * len(row) # Azul profesional
    elif "ENTREGA" in obs:
        style = ['color: #28B463'] * len(row) # Verde profesional
    return style

def pagina_datos_y_stock():
    st.title("📊 Panel de Control y Datos")
    if not os.path.exists(DATA_FILE):
        st.warning("⚠️ Aún no se han registrado datos. El archivo no existe.")
        return
    try:
        df_original = pd.read_excel(DATA_FILE)
    except Exception as e:
        st.error(f"No se pudo leer el archivo Excel. Puede estar dañado. Error: {e}")
        return
    st.markdown("---")
    st.subheader("🔍 Filtros de Visualización")
    col1, col2 = st.columns(2)
    with col1:
        lugares_disponibles = sorted(df_original['Lugar'].dropna().unique().tolist())
        lugar_filtro = st.selectbox("Filtrar por Lugar", ["Todos"] + lugares_disponibles)
    with col2:
        if lugar_filtro != "Todos":
            minas_disponibles = sorted(df_original[df_original['Lugar'] == lugar_filtro]['Mina'].dropna().unique().tolist())
            mina_filtro = st.selectbox("Filtrar por Mina", ["Todos"] + minas_disponibles)
        else:
            mina_filtro = "Todos"
            st.selectbox("Filtrar por Mina", ["Todos"], disabled=True)
    df_filtrado = df_original.copy()
    if lugar_filtro != "Todos":
        df_filtrado = df_filtrado[df_filtrado['Lugar'] == lugar_filtro]
    if mina_filtro != "Todos":
        df_filtrado = df_filtrado[df_filtrado['Mina'] == mina_filtro]
    st.markdown("---")
    st.subheader("📦 Stock Actual (Según Filtro)")
    columnas_numericas = [
        "Fulminantes_Unid", "Dinamita_Unid", "Emulnor_Unid",
        "Mecha_m", "Nitrato_kg", "Petroleo_GL"
    ]
    for col in columnas_numericas:
        if col in df_filtrado.columns:
            df_filtrado[col] = pd.to_numeric(df_filtrado[col], errors='coerce').fillna(0)
        else:
            df_filtrado[col] = 0
    df_filtrado["Observaciones"] = df_filtrado["Observaciones"].fillna("").astype(str).str.upper()
    stock_ini = df_filtrado[df_filtrado["Observaciones"].str.contains("STOCK INICIAL")]
    entregas = df_filtrado[df_filtrado["Observaciones"].str.contains("ENTREGA")]
    consumos = df_filtrado[~df_filtrado["Observaciones"].str.contains("STOCK INICIAL|ENTREGA")]
    suma_stock_ini = stock_ini[columnas_numericas].sum()
    suma_entregas = entregas[columnas_numericas].sum()
    suma_consumos = consumos[columnas_numericas].sum()
    stock_actual = (suma_stock_ini + suma_entregas) - suma_consumos
    st.dataframe(stock_actual.to_frame(name="Stock Actual").style.format("{:,.2f}"), use_container_width=True)
    st.markdown("---")
    st.subheader("📋 Datos Registrados (Según Filtro)")
    df_filtrado_con_indice = df_filtrado.reset_index()
    df_filtrado_con_indice['display_text'] = df_filtrado_con_indice.apply(
        lambda row: f"Fila {row['index']}: {str(pd.to_datetime(row.get('Fecha')).date())} - {row.get('Maestro', '')} - {str(row.get('Observaciones', ''))[:30]}...",
        axis=1
    )
    filas_a_eliminar_display = st.multiselect(
        "Selecciona las filas que deseas eliminar:",
        options=df_filtrado_con_indice['display_text']
    )
    if st.button("Eliminar Filas Seleccionadas"):
        if not filas_a_eliminar_display:
            st.warning("Por favor, selecciona al menos una fila para eliminar.")
        else:
            st.session_state['filas_a_eliminar_display'] = filas_a_eliminar_display
    if 'filas_a_eliminar_display' in st.session_state:
        st.warning(f"**⚠️ ¿Estás seguro de que quieres eliminar {len(st.session_state['filas_a_eliminar_display'])} fila(s)?** Esta acción es irreversible.")
        col_confirm, col_cancel = st.columns(2)
        if col_confirm.button("✅ Sí, eliminar"):
            textos_a_eliminar = st.session_state.pop('filas_a_eliminar_display')
            indices_originales_a_eliminar = df_filtrado_con_indice[df_filtrado_con_indice['display_text'].isin(textos_a_eliminar)]['index']
            df_final = df_original.drop(indices_originales_a_eliminar)
            df_final.to_excel(DATA_FILE, index=False)
            st.success("Filas eliminadas correctamente.")
            st.rerun()
        if col_cancel.button("❌ No, cancelar"):
            del st.session_state['filas_a_eliminar_display']
            st.rerun()
    if "Fecha" in df_filtrado.columns:
        df_filtrado["Fecha"] = pd.to_datetime(df_filtrado["Fecha"]).dt.date
    st.dataframe(df_filtrado.style.apply(highlight_rows, axis=1), use_container_width=True)
    if st.button("📥 Preparar archivo Excel para descargar (Datos Filtrados)"):
        output = BytesIO()
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            df_filtrado.to_excel(writer, index=False, sheet_name='DatosFiltrados')
        output.seek(0)
        st.download_button(
            label="⬇️ Descargar Excel",
            data=output,
            file_name=f"reporte_filtrado_{lugar_filtro}_{mina_filtro}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

# --- APLICACIONES / PÁGINAS ---
def app_formulario():
    st.markdown('<h1 style="color:gold;">📋 Registro de Consumo</h1>', unsafe_allow_html=True)
    if 'consumo_form_id' not in st.session_state:
        st.session_state.consumo_form_id = 0
    lugar = st.radio("Lugar", ["Huamancayan", "Pacollon"], horizontal=True)
    if lugar == "Huamancayan":
        mina_options = ["Nivel 03", "Nivel 04"]
    else:
        mina_options = ["Carcelruri"]
    with st.form(key=f"consumo_form_{st.session_state.consumo_form_id}"):
        fecha = st.date_input("Fecha", value=date.today())
        mina = st.selectbox("Mina", mina_options)
        maestro = st.text_input("Nombre del maestro")
        guardia = st.radio("Guardia", ["Día", "Noche"], horizontal=True)
        nombre_labor = st.text_input("Nombre de labor")
        st.markdown("---")
        col1, col2 = st.columns(2)
        with col1:
            fulminantes = st.number_input("Fulminantes (Unid.)", min_value=0, step=1)
            dinamita = st.number_input("Dinamita (Unid.)", min_value=0, step=1)
            emulnor = st.number_input("Emulnor (Unid.)", min_value=0, step=1)
        with col2:
            mecha = st.number_input("Mecha de seguridad (m)", min_value=0.0, step=0.1, format="%.2f")
            nitrato = st.number_input("Nitrato (kg)", min_value=0.0, step=0.1, format="%.2f")
            petroleo = st.number_input("Petróleo (GL)", min_value=0.0, step=0.1, format="%.2f")
        st.markdown("**¿En qué se gastó el petróleo? (Máx. 2 opciones)**")
        opciones_petroleo = ["COMPRESORA", "SCOOP", "VOLADURA", "CAMION", "CAMIONETA"]
        seleccion_petroleo = []
        cols = st.columns(len(opciones_petroleo))
        for i, op in enumerate(opciones_petroleo):
            if cols[i].checkbox(op, key=f"consumo_check_{op}"):
                seleccion_petroleo.append(op)
        observaciones = st.text_area("Observaciones")
        submitted = st.form_submit_button("Revisar para Guardar")
    if submitted:
        if not maestro.strip() or not nombre_labor.strip():
            st.error("❗ Por favor, completa los campos 'Nombre del maestro' y 'Nombre de labor'.")
        elif len(seleccion_petroleo) > 2:
            st.error("❗ Solo puedes seleccionar hasta 2 opciones de uso del petróleo.")
        else:
            st.session_state['pending_data'] = {
                "fecha": fecha, "lugar": lugar, "mina": mina, "maestro": maestro, "guardia": guardia, 
                "nombre_labor": nombre_labor, "fulminantes": fulminantes, "dinamita": dinamita, 
                "emulnor": emulnor, "mecha": mecha, "nitrato": nitrato, "petroleo": petroleo, 
                "seleccion_petroleo": seleccion_petroleo, "observaciones": observaciones
            }
    if 'pending_data' in st.session_state:
        st.warning("⚠️ ¿Estás seguro de que deseas guardar estos datos de forma definitiva?")
        col_confirm, col_cancel = st.columns(2)
        if col_confirm.button("✅ Sí, guardar"):
            data = st.session_state.pop('pending_data')
            zona_peru = pytz.timezone("America/Lima")
            ahora = datetime.now(zona_peru)
            datos_a_guardar = {
                "Fecha": data['fecha'].strftime("%Y-%m-%d"), "Lugar": data['lugar'], "Mina": data['mina'],
                "Maestro": data['maestro'], "Guardia": data['guardia'], "Nombre_labor": data['nombre_labor'],
                "Fulminantes_Unid": data['fulminantes'], "Dinamita_Unid": data['dinamita'],
                "Emulnor_Unid": data['emulnor'], "Mecha_m": data['mecha'],
                "Nitrato_kg": data['nitrato'], "Petroleo_GL": data['petroleo'],
                "Usos_petroleo": ", ".join(data['seleccion_petroleo']), "Observaciones": data['observaciones'],
                "Usuario": st.session_state.get("user", "desconocido"),
                "Fecha_registro": ahora.strftime("%Y-%m-%d"), "Hora_registro": ahora.strftime("%H:%M:%S")
            }
            guardar_datos(datos_a_guardar)
            st.success("✅ Datos guardados correctamente. El formulario está listo para un nuevo registro.")
            st.session_state.consumo_form_id += 1
            st.rerun()
        if col_cancel.button("❌ No, cancelar"):
            del st.session_state['pending_data']
            st.session_state.consumo_form_id += 1
            st.rerun()

def app_entregas():
    st.title("📦 Movimientos de Inventario")
    st.info("Utiliza 'STOCK INICIAL' para registrar el material sobrante. Usa 'ENTREGA A MINA' para nuevos ingresos.")
    if 'entrega_form_id' not in st.session_state:
        st.session_state.entrega_form_id = 0
    opcion = st.radio("Selecciona el tipo de movimiento:", ["ENTREGA A MINA", "STOCK INICIAL"], horizontal=True)
    tipo_observacion = "ENTREGA" if opcion == "ENTREGA A MINA" else "STOCK INICIAL"
    st.markdown(f"<h2 style='color:gold;'>Formulario de {opcion}</h2>", unsafe_allow_html=True)
    with st.form(key=f"form_{tipo_observacion}_{st.session_state.entrega_form_id}"):
        fecha = st.date_input("Fecha", value=date.today())
        lugar = st.radio("Lugar", ["Huamancayan", "Pacollon"], horizontal=True, key="lugar_entrega")
        responsable = st.text_input("Responsable")
        st.markdown("---")
        col1, col2 = st.columns(2)
        with col1:
            fulminantes = st.number_input("Fulminantes (Unid.)", min_value=0, step=1)
            dinamita = st.number_input("Dinamita (Unid.)", min_value=0, step=1)
            emulnor = st.number_input("Emulnor (Unid.)", min_value=0, step=1)
        with col2:
            mecha = st.number_input("Mecha de seguridad (m)", min_value=0.0, format="%.2f")
            nitrato = st.number_input("Nitrato (kg)", min_value=0.0, format="%.2f")
            petroleo = st.number_input("Petróleo (GL)", min_value=0.0, format="%.2f")
        observaciones = st.text_area("Observaciones Adicionales")
        submitted = st.form_submit_button(f"Revisar para Guardar {opcion}")
    if submitted:
        if not responsable.strip():
            st.error("❗ El campo 'Responsable' es obligatorio.")
        else:
            st.session_state[f'pending_entrega_{tipo_observacion}'] = {
                "fecha": fecha, "lugar": lugar, "responsable": responsable, "fulminantes": fulminantes,
                "dinamita": dinamita, "emulnor": emulnor, "mecha": mecha, "nitrato": nitrato,
                "petroleo": petroleo, "observaciones": observaciones, "tipo": tipo_observacion
            }
    if f'pending_entrega_{tipo_observacion}' in st.session_state:
        st.warning(f"⚠️ ¿Estás seguro de guardar este registro de {opcion}?")
        col_confirm, col_cancel = st.columns(2)
        if col_confirm.button("✅ Sí, guardar", key=f"confirm_{tipo_observacion}"):
            data = st.session_state.pop(f'pending_entrega_{tipo_observacion}')
            zona_peru = pytz.timezone("America/Lima")
            ahora = datetime.now(zona_peru)
            datos_a_guardar = {
                "Fecha": data['fecha'].strftime("%Y-%m-%d"), "Lugar": data['lugar'], "Mina": "", 
                "Maestro": data['responsable'], "Guardia": "", "Nombre_labor": "",
                "Fulminantes_Unid": data['fulminantes'], "Dinamita_Unid": data['dinamita'],
                "Emulnor_Unid": data['emulnor'], "Mecha_m": data['mecha'], "Nitrato_kg": data['nitrato'],
                "Petroleo_GL": data['petroleo'], "Usos_petroleo": "",
                "Observaciones": f"{data['tipo']} - {data['observaciones']}",
                "Usuario": st.session_state.get("user", "desconocido"),
                "Fecha_registro": ahora.strftime("%Y-%m-%d"), "Hora_registro": ahora.strftime("%H:%M:%S")
            }
            guardar_datos(datos_a_guardar)
            st.success("✅ Datos guardados correctamente. El formulario está listo para un nuevo registro.")
            st.session_state.entrega_form_id += 1
            st.rerun()
        if col_cancel.button("❌ No, cancelar", key=f"cancel_{tipo_observacion}"):
            del st.session_state[f'pending_entrega_{tipo_observacion}']
            st.session_state.entrega_form_id += 1
            st.rerun()

# --- Menú principal ---
def menu_admin(usuarios):
    st.sidebar.subheader("⚙️ Panel de Administración")
    opciones = ["Panel de Control", "Registrar consumo", "Movimientos de Inventario", "Registrar usuario", "Cambiar contraseñas", "Eliminar usuario"]
    opcion = st.sidebar.radio("Opciones:", opciones, key="menu_admin")
    if opcion == "Panel de Control":
        pagina_datos_y_stock()
    elif opcion == "Registrar consumo":
        app_formulario()
    elif opcion == "Movimientos de Inventario":
        app_entregas()
    elif opcion == "Registrar usuario":
        registrar_usuario(usuarios)
    elif opcion == "Cambiar contraseñas":
        cambiar_contrasenas_admin(usuarios)
    elif opcion == "Eliminar usuario":
        eliminar_usuario(usuarios)

def main():
    st.set_page_config(layout="wide")
    usuarios = cargar_usuarios()
    if "logged_in" not in st.session_state or not st.session_state["logged_in"]:
        login(usuarios)
    else:
        st.sidebar.markdown(f"👤 Usuario: **{st.session_state['user']}**")
        st.sidebar.markdown(f"🔑 Rol: **{st.session_state['role']}**")
        boton_salir()
        if st.session_state.get("role") == "admin":
            menu_admin(usuarios)
        else:
            st.sidebar.subheader("Menú de Usuario")
            st.sidebar.radio("Opciones:", ["Registrar consumo"], key="menu_usuario", disabled=True)
            app_formulario()

if __name__ == "__main__":
    main()
import streamlit as st
import pandas as pd
import os
from datetime import datetime

st.set_page_config(page_title="Control DSP04", page_icon="🦷", layout="centered")

# Usamos exactamente el nombre de tu archivo oficial
FILE_NAME = "3 FORMATO SIS-SB DSP04.xlsx"

def inicializar_excel():
    """Asegura que el archivo tenga la pestaña para guardar los registros limpios sin romper la matriz original"""
    if os.path.exists(FILE_NAME):
        try:
            # Intentamos leer si ya existe nuestra pestaña de datos
            pd.read_excel(FILE_NAME, sheet_name="Pacientes_Registrados")
        except ValueError:
            # Si no existe, la creamos manteniendo la hoja original intacta
            with pd.ExcelWriter(FILE_NAME, engine="openpyxl", mode="a", if_sheet_exists="new") as writer:
                df_vacio = pd.DataFrame(columns=[
                    "Fecha", "Edad", "Rango_Edad", "Sexo", "Tipo_Consulta", 
                    "Alta", "Tipo_Atencion", "Tratamientos", "Grupo_Priorizado", "Diagnostico"
                ])
                df_vacio.to_excel(writer, sheet_name="Pacientes_Registrados", index=False)

def obtener_rango_edad(edad):
    """Asigna el rango de edad exacto según las columnas del formato oficial DSP04"""
    if edad <= 4:
        return "0 a 4 años"
    elif edad <= 9:
        return "5 a 9 años"
    elif edad <= 19:
        return "10 a 19 años"
    elif edad <= 24:
        return "20 a 24 años"
    elif edad <= 45:
        return "25 a 45 años"
    elif edad <= 59:
        return "46 a 59 años"
    else:
        return "60 y +"

# Inicializar la estructura
inicializar_excel()

st.title("🦷 Registro Oficial - SIS-SB DSP04")
st.write("Ingresa los datos del paciente atendido en el turno:")

with st.form("formulario_dsp04", clear_on_submit=True):
    # 1. Datos Demográficos Básicos
    col1, col2 = st.columns(2)
    with col1:
        edad = st.number_input("Edad del Paciente", min_value=0, max_value=120, step=1, value=25)
    with col2:
        sexo = st.selectbox("Género / Sexo", ["Femenino", "Masculino"])
    
    st.markdown("---")
    
    # 2. Condición de la Consulta (Regla de Oro de la Red Ambulatoria)
    tipo_consulta = st.radio(
        "Tipo de Consulta (Condición del Paciente)",
        ["Sucesivas", "Ingresos"],
        help="Ingreso: Primera vez en TODA la red ambulatoria en el año. Sucesiva: Ya asistió a algún ambulatorio este año."
    )
    
    alta = st.selectbox("¿Se le otorgó la ALTAS al paciente hoy?", ["No", "Sí"])
    
    tipo_atencion = st.selectbox(
        "Clasificación de la Atención (Tipo de Consulta)", 
        ["Curativas Restaurativas", "Emergencia", "Preventivas"]
    )
    
    st.markdown("---")
    
    # 3. Bloque de Tratamientos Aplicados (Selección Múltiple)
    st.subheader("🛠️ Actividades y Tratamientos Realizados")
    st.write("Selecciona todo lo que le hayas aplicado al paciente en esta cita:")
    
    # Listado basado estrictamente en el formato DSP04
    tratamientos_seleccionados = []
    
    # Sub-bloque Preventivo
    with st.expander("📍 Actividades Preventivas", expanded=True):
        if st.checkbox("Control de Placa en Centros de Salud"): tratamientos_seleccionados.append("Control de Placa")
        if st.checkbox("Topificaciones de Flúor con gel"): tratamientos_seleccionados.append("Flúor en gel")
        if st.checkbox("Aplicaciones de Sellantes fosas y fisuras"): tratamientos_seleccionados.append("Sellantes")
        if st.checkbox("Profilaxis"): tratamientos_seleccionados.append("Profilaxis")
        if st.checkbox("Charlas Educativas en Centros de Salud"): tratamientos_seleccionados.append("Charlas")
        if st.checkbox("Historia Clínica (Apertura/Llenado)"): tratamientos_seleccionados.append("Historia Clínica")
        if st.checkbox("Placas Rx (Radiografías)"): tratamientos_seleccionados.append("Placas Rx")

    # Sub-bloque Curativo (Calzas, Endodoncia, Periodoncia, Cirugía)
    with st.expander("📍 Actividades Curativas y Restaurativas", expanded=True):
        st.write("**Obturaciones (Calzas):**")
        if st.checkbox("Amalgama en Diente Temporal"): tratamientos_seleccionados.append("Amalgama T")
        if st.checkbox("Resina en Diente Temporal"): tratamientos_seleccionados.append("Resina T")
        if st.checkbox("Amalgama en Diente Permanente"): tratamientos_seleccionados.append("Amalgama P")
        if st.checkbox("Resina en Diente Permanente"): tratamientos_seleccionados.append("Resina P")
        
        st.write("**Endodoncia y Periodoncia:**")
        if st.checkbox("Conductos Obturados"): tratamientos_seleccionados.append("Conductos")
        if st.checkbox("Pulpotomías y Momificación"): tratamientos_seleccionados.append("Pulpotomía")
        if st.checkbox("Tartrectomía (Limpieza Dental)"): tratamientos_seleccionados.append("Tartrectomia")
        if st.checkbox("Raspado y curetaje periodontal"): tratamientos_seleccionados.append("Raspado")
        
        st.write("**Cirugía Bucal / Extracciones:**")
        if st.checkbox("Exodoncia de Dientes Temporales (Extracción)"): tratamientos_seleccionados.append("Exodoncia T")
        if st.checkbox("Exodoncia de Dientes Permanentes (Extracción)"): tratamientos_seleccionados.append("Exodoncia P")
        if st.checkbox("Cirugía Bucal Menor"): tratamientos_seleccionados.append("Cirugía Menor")
    
    # Medicados / Referidos
    if st.checkbox("Paciente Medicado"): tratamientos_seleccionados.append("Medicados")
    if st.checkbox("Paciente Referido a otro centro/especialista"): tratamientos_seleccionados.append("Referidos")

    # 4. CONDICIONAL: SECCIÓN VIGILANCIA EPIDEMIOLÓGICA (Solo si es INGRESO)
    grupo_priorizado = "Ninguno"
    diagnostico = "Ninguno"
    
    if tipo_consulta == "Ingresos":
        st.markdown("---")
        st.subheader("⚠️ Vigilancia Epidemiológica (Solo para Ingresos)")
        st.info("Esta sección se habilitó automáticamente porque el paciente es un INGRESO.")
        
        grupo_priorizado = st.selectbox(
            "Grupos Priorizados", 
            ["Ninguno", "Embarazadas", "Discapacitados", "Etnia/Indígena", "Privados de Libertad"]
        )
        
        diagnostico = st.selectbox(
            "Diagnóstico / Enfermedad Principal",
            [
                "Caries dental", "Enfermedad Periodontal", "Complicación Pulpar", 
                "Alveolitis", "Caso presunto de cáncer bucal", "Mortalidad dentaria periodontal", 
                "Mortalidad dentaria por caries", "Estomatitis subprótesica", "Maloclusiones", 
                "Traumatismos", "Fluorosis Dental", "Malformaciones Congénitas", "Otro Diagnóstico"
            ]
        )

    # Botón de envío
    boton_guardar = st.form_submit_button("Guardar Registro del Paciente")

if boton_guardar:
    if not tratamientos_seleccionados and tipo_atencion != "Preventivas":
        st.warning("Por favor, selecciona al menos un tratamiento o actividad realizada antes de guardar.")
    else:
        # Calcular variables automáticas
        rango_edad = obtener_rango_edad(edad)
        fecha_actual = datetime.now().strftime("%Y-%m-%d %H:%M")
        
        # Unificar la lista de tratamientos en un texto plano separado por comas
        txt_tratamientos = ", ".join(tratamientos_seleccionados) if tratamientos_seleccionados else "Solo Diagnóstico"
        
        nuevo_registro = {
            "Fecha": fecha_actual,
            "Edad": edad,
            "Rango_Edad": rango_edad,
            "Sexo": sexo,
            "Tipo_Consulta": tipo_consulta,
            "Alta": alta,
            "Tipo_Atencion": tipo_atencion,
            "Tratamientos": txt_tratamientos,
            "Grupo_Priorizado": grupo_priorizado,
            "Diagnostico": diagnostico
        }
        
        # Guardar en la pestaña limpia del archivo Excel real
        if os.path.exists(FILE_NAME):
            df_actual = pd.read_excel(FILE_NAME, sheet_name="Pacientes_Registrados")
            df_nuevo = pd.DataFrame([nuevo_registro])
            df_final = pd.concat([df_actual, df_nuevo], ignore_index=True)
            
            with pd.ExcelWriter(FILE_NAME, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                df_final.to_excel(writer, sheet_name="Pacientes_Registrados", index=False)
                
            st.success(f"¡Paciente ({rango_edad}, {sexo}) registrado con éxito! Guardado en la base de datos interna.")
        else:
            st.error(f"No se encontró el archivo '{FILE_NAME}' en esta carpeta. Asegúrate de que el nombre sea exacto.")

st.markdown("---")
st.subheader("📥 Exportar Datos")
st.write("Presiona el botón para descargar el archivo Excel con todos los pacientes acumulados en la pestaña limpia:")

if os.path.exists(FILE_NAME):
    with open(FILE_NAME, "rb") as file:
        st.download_button(
            label="Descargar Formato DSP04 Actualizado (.xlsx)",
            data=file,
            file_name=FILE_NAME,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
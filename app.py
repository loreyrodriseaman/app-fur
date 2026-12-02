"""App local para completar el FUR a partir del estado de avance.

Ejecutar:  streamlit run app.py   (o con iniciar_windows.bat / iniciar_mac.command)
Todo se procesa en este computador; no se envían datos a internet.
"""
import datetime as dt
import os
import re
import subprocess
import sys

import streamlit as st

# Si alguien abre este archivo con "python app.py" o con doble clic, se relanza
# correctamente con "streamlit run" (evita el aviso "streamlit run yourscript.py").
if __name__ == "__main__":
    from streamlit.runtime.scriptrunner import get_script_run_ctx

    if get_script_run_ctx() is None:
        from pathlib import Path

        cred = Path.home() / ".streamlit" / "credentials.toml"  # evita la pregunta del correo
        if not cred.exists():
            cred.parent.mkdir(exist_ok=True)
            cred.write_text('[general]\nemail = ""\n', encoding="utf-8")
        os.environ["FUR_LOCAL"] = "1"
        sys.exit(subprocess.call([sys.executable, "-m", "streamlit", "run", __file__,
                                  "--server.address", "localhost"]))

import importlib  # noqa: E402

import fur_core as fc  # noqa: E402

# Streamlit vuelve a ejecutar app.py pero deja en memoria la versión anterior de fur_core.
# Si el archivo cambió (por ejemplo, tras una actualización en GitHub), se recarga.
if getattr(fc, "_VERSION_CARGADA", None) != os.path.getmtime(fc.__file__):
    fc = importlib.reload(fc)
    fc._VERSION_CARGADA = os.path.getmtime(fc.__file__)

st.set_page_config(page_title="Completar FUR", page_icon="📝", layout="wide")

# Evita que el traductor automático del navegador (Chrome/Edge) modifique la página:
# eso provoca el error "removeChild ... no es un hijo de este nodo".
import streamlit.components.v1 as components  # noqa: E402

components.html("""<script>
const d = window.parent.document;
d.documentElement.lang = "es";
d.documentElement.setAttribute("translate", "no");
d.documentElement.classList.add("notranslate");
if (!d.querySelector('meta[name="google"]')) {
  const m = d.createElement("meta"); m.name = "google"; m.content = "notranslate"; d.head.appendChild(m);
}
</script>""", height=0)
st.title("📝 Completar FUR desde el estado de avance")
if os.environ.get("FUR_LOCAL") == "1":
    st.caption("Los archivos se procesan solo en este computador. Revise siempre el resultado antes de firmar.")
else:
    st.warning("Versión web: el archivo que suba se procesa en un servidor de internet (Streamlit Cloud) "
               "y no se guarda. Si prefiere, borre o cambie los datos personales del estudiante antes de subirlo. "
               "Revise siempre el resultado antes de firmar.")

# ------------------------------------------------------------------ 1. tipo y archivo
col1, col2 = st.columns([1, 2])
with col1:
    tipo = st.selectbox("1. Tipo de diagnóstico (plantilla FUR)", list(fc.PLANTILLAS),
                        format_func=lambda k: fc.PLANTILLAS[k][0])
with col2:
    archivos = st.file_uploader("2. Suba el estado de avance y los demás informes (puede elegir varios: "
                                "psicológico, fonoaudiológico, pedagógico...)",
                                type=["docx", "pdf", "txt", "doc", "odt", "rtf"], accept_multiple_files=True)

ruta = fc.CARPETA_PLANTILLAS / fc.PLANTILLAS[tipo][1]


@st.cache_data(show_spinner=False)
def campos_de(ruta_str, version):  # "version" renueva la memoria cuando cambia fur_core.py
    return fc.leer_campos(ruta_str)


campos = campos_de(str(ruta), os.path.getmtime(fc.__file__))

if st.button("3. Generar apartados del FUR", type="primary", disabled=not archivos):
    leidos = []
    for archivo in archivos:
        try:
            leidos.append(fc.extraer_estado_avance(archivo.name, archivo.getvalue()))
        except Exception as e:  # noqa: BLE001
            st.error(f"No se pudo leer «{archivo.name}»: {e}")
    if not leidos:
        st.stop()
    ea = fc.unir_estados(leidos)
    valores = fc.proponer_valores(campos, ea)
    profesionales = fc.completar_reglas(campos, ea, valores, tipo, n_archivos=len(leidos))
    fc.redactar_campos(campos, ea, valores, tipo, n_archivos=len(leidos))
    fc.completar_evaluacion_apoyos(campos, ea, valores, tipo)
    fc.completar_filas_apoyo(campos, valores, profesionales)
    for c in campos:  # año actual por defecto
        if c.clave == "anio" and c.idx not in valores:
            a = str(dt.date.today().year)
            valores[c.idx] = a[2:] if fc.norm(c.etiqueta).endswith(" 20") else a
    st.session_state.update(ea=ea, propuestos=valores, tipo_generado=tipo, profesionales=profesionales,
                            doc_listo=None, doc_error=None)
    for k in [k for k in st.session_state if str(k).startswith("f_")]:
        del st.session_state[k]

if "propuestos" not in st.session_state or st.session_state.get("tipo_generado") != tipo:
    st.info("Elija el tipo de diagnóstico, suba el estado de avance y presione **Generar apartados del FUR**.")
    st.stop()

ea = st.session_state.ea
propuestos = st.session_state.propuestos

# ------------------------------------------------------------------ resumen
textos = [c for c in campos if c.tipo == "texto"]
llenos = [c for c in textos if propuestos.get(c.idx)]
ident = [c for c in textos if c.clave]
largos = [c for c in textos if c.largo and not c.clave]
m1, m2, m3 = st.columns(3)
m1.metric("Campos de texto completados", f"{len(llenos)} de {len(textos)}")
m2.metric("Datos de identificación", f"{sum(1 for c in ident if propuestos.get(c.idx))} de {len(ident)}")
m3.metric("Apartados de desarrollo", f"{sum(1 for c in largos if propuestos.get(c.idx))} de {len(largos)}")

profs = st.session_state.get("profesionales") or []
if profs:
    st.success("Profesionales encontrados en los documentos: "
               + "; ".join(f"{p.nombre} ({p.profesion})" for p in profs))
else:
    st.info("No se encontraron nombres de profesionales en los documentos. Puede escribirlos en la tabla "
            "«Profesionales que han participado».")

with st.expander("Ver texto extraído de los documentos (para copiar y pegar)"):
    for ap in ea.apartados:
        st.markdown(f"**{ap.titulo}**")
        st.text(ap.contenido)

solo_vacios = st.toggle("Mostrar solo los campos que quedaron en blanco", value=False)
st.markdown("### 4. Revise y edite los apartados")
st.caption("🟢 completado automáticamente · ⚪ en blanco. Puede escribir o corregir cualquier campo.")

# agrupar por sección
secciones: dict[str, list] = {}
for c in campos:
    secciones.setdefault(c.seccion or "General", []).append(c)

for sec, cs in secciones.items():
    vis = [c for c in cs if not (solo_vacios and (c.tipo == "casilla" or propuestos.get(c.idx)))]
    if not vis:
        continue
    n_ok = sum(1 for c in cs if c.tipo == "texto" and propuestos.get(c.idx))
    n_tx = sum(1 for c in cs if c.tipo == "texto")
    with st.expander(f"{sec[:90]}  —  {n_ok}/{n_tx} completados", expanded=False):
        for c in vis:
            key = f"f_{c.idx}"
            if c.tipo == "casilla":
                st.checkbox(("🟢 " if propuestos.get(c.idx) else "") + c.etiqueta, key=key,
                            value=bool(propuestos.get(c.idx)))
                continue
            v = propuestos.get(c.idx, "")
            marca = "🟢" if v else "⚪"
            etiqueta = f"{marca} {c.etiqueta}"
            if c.largo or len(str(v)) > 80:
                st.text_area(etiqueta, value=v, key=key, height=120)
            else:
                st.text_input(etiqueta, value=v, key=key)

# ------------------------------------------------------------------ descarga
valores_finales = {}
for c in campos:
    key = f"f_{c.idx}"
    if key in st.session_state:
        valores_finales[c.idx] = st.session_state[key]
    elif propuestos.get(c.idx):
        valores_finales[c.idx] = propuestos[c.idx]

nombre_est = next((valores_finales.get(c.idx) for c in campos if c.clave == "nombre_estudiante"
                   and valores_finales.get(c.idx)), "estudiante")
nombre_arch = re.sub(r"[^\w\-]+", "_", f"FUR_{tipo}_{nombre_est}").strip("_") + ".docx"

st.markdown("### 5. Descargar")
if fc.word_disponible():
    st.caption("Recomendado: el formato original (.doc) usa la plantilla modelo tal cual, con el mismo diseño. "
               "Se prepara con Microsoft Word y tarda unos segundos.")
    if st.button("Preparar FUR en formato original (.doc)", type="primary"):
        with st.spinner("Word está completando el FUR..."):
            try:
                st.session_state.doc_listo = fc.rellenar_doc_con_word(tipo, campos, valores_finales)
                st.session_state.doc_error = None
            except Exception as e:  # noqa: BLE001
                st.session_state.doc_listo, st.session_state.doc_error = None, str(e)
    if st.session_state.get("doc_error"):
        st.error("No se pudo preparar el .doc con Word. Use la descarga .docx de abajo.\n\n"
                 f"Detalle: {st.session_state.doc_error}")
    if st.session_state.get("doc_listo"):
        st.download_button("⬇️ Descargar FUR (.doc, formato original)", data=st.session_state.doc_listo,
                           file_name=nombre_arch.replace(".docx", ".doc"), type="primary",
                           mime="application/msword")
st.download_button("⬇️ Descargar FUR completado (.docx)", data=fc.rellenar(ruta, valores_finales),
                   file_name=nombre_arch,
                   mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

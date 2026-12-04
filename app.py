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

ESTILO = """<style>
html, body, p, label, input, textarea, button, h1, h2, h3, .fur-hero, .fur-paso, .fur-aviso, .fur-chip {
  font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
}
.block-container { max-width: 1100px; padding-top: 2rem; padding-bottom: 4rem; }
[data-testid="stHeader"] { background: transparent; }

/* Encabezado */
.fur-hero {
  display: flex; align-items: center; gap: 1.1rem;
  background: linear-gradient(120deg, #f0fdf4 0%, #dcfce7 100%);
  color: #14532d; border: 1px solid #bbf7d0; border-radius: 20px; padding: 1.5rem 1.8rem; margin-bottom: 1rem;
  box-shadow: 0 8px 24px -14px rgba(22,163,74,.45);
}
.fur-hero-icono { font-size: 2.6rem; background: #ffffff; border-radius: 16px; box-shadow: 0 2px 8px -3px rgba(22,163,74,.35);
  width: 4.2rem; height: 4.2rem; display: flex; align-items: center; justify-content: center; }
.fur-hero-titulo { font-size: 2rem; font-weight: 800; line-height: 1.1; letter-spacing: -.01em; }
.fur-hero-sub { font-size: 1.02rem; color: #3f6b4f; margin-top: .25rem; }

/* Avisos */
.fur-aviso { border-radius: 12px; padding: .7rem 1rem; font-size: .92rem; margin-bottom: 1.2rem; }
.fur-aviso-ok { background: #ecfdf5; color: #065f46; border: 1px solid #a7f3d0; }
.fur-aviso-web { background: #fffbeb; color: #78350f; border: 1px solid #fde68a; }

/* Pasos */
.fur-paso { display: flex; align-items: flex-start; gap: .75rem; margin: .2rem 0 .6rem 0; }
.fur-num { flex: none; width: 2rem; height: 2rem; border-radius: 50%; background: #22a55a; color: #fff;
  font-weight: 800; display: flex; align-items: center; justify-content: center; font-size: 1rem; }
.fur-paso-titulo { font-size: 1.18rem; font-weight: 800; color: #166534; line-height: 2rem; }
.fur-paso-ayuda { font-size: .88rem; color: #64748b; margin-top: -.2rem; }

/* Tarjetas (contenedores con borde) */
[data-testid="stVerticalBlockBorderWrapper"] {
  background: #ffffff; border-radius: 16px !important; border-color: #e2e8f0 !important;
  box-shadow: 0 2px 10px -4px rgba(15,23,42,.08);
}

/* Métricas */
[data-testid="stMetric"] { background: #f3fcf6; border: 1px solid #dcfce7; border-radius: 14px; padding: .8rem 1rem; }
[data-testid="stMetricLabel"] p { color: #22a55a; font-weight: 700; }
[data-testid="stMetricValue"] { color: #166534; font-weight: 800; }

/* Botones */
.stButton > button, .stDownloadButton > button {
  border-radius: 999px !important; font-weight: 700 !important; padding: .55rem 1.4rem !important;
  transition: transform .08s ease, box-shadow .15s ease;
}
.stButton > button[kind="primary"], .stDownloadButton > button[kind="primary"] {
  box-shadow: 0 6px 16px -6px rgba(34,165,90,.6);
}
.stButton > button:hover, .stDownloadButton > button:hover { transform: translateY(-1px); }

/* Desplegables de secciones */
[data-testid="stExpander"] details {
  border-radius: 14px !important; border: 1px solid #e2e8f0 !important; background: #fff;
  box-shadow: 0 1px 6px -3px rgba(15,23,42,.08);
}
[data-testid="stExpander"] summary { font-weight: 700; color: #1f2937; }
[data-testid="stExpander"] summary:hover { color: #22a55a; }

/* Campos */
.stTextInput input, .stTextArea textarea { border-radius: 10px !important; }
[data-testid="stFileUploaderDropzone"] { border-radius: 14px; border: 2px dashed #a7e8bd; background: #f3fcf6; }

/* Leyenda */
.fur-leyenda { display: flex; gap: .6rem; flex-wrap: wrap; margin: .2rem 0 .8rem 0; font-size: .88rem; }
.fur-chip { border-radius: 999px; padding: .2rem .75rem; font-weight: 600; }
.fur-chip-ok { background: #dcfce7; color: #166534; }
.fur-chip-vacio { background: #f1f5f9; color: #475569; }
</style>"""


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
st.markdown(ESTILO, unsafe_allow_html=True)
st.markdown("""<div class="fur-hero">
  <div class="fur-hero-icono">📝</div>
  <div>
    <div class="fur-hero-titulo">Completar FUR</div>
    <div class="fur-hero-sub">Formulario Único de Reevaluación a partir del estado de avance</div>
  </div>
</div>""", unsafe_allow_html=True)
if os.environ.get("FUR_LOCAL") == "1":
    st.markdown('<div class="fur-aviso fur-aviso-ok">🔒 Los archivos se procesan solo en este computador. '
                'Revise siempre el resultado antes de firmar.</div>', unsafe_allow_html=True)
else:
    st.markdown('<div class="fur-aviso fur-aviso-web">⚠️ <b>Versión web:</b> el archivo que suba se procesa en un '
                'servidor de internet (Streamlit Cloud) y no se guarda. Si prefiere, borre o cambie los datos '
                'personales del estudiante antes de subirlo. Revise siempre el resultado antes de firmar.</div>',
                unsafe_allow_html=True)


def paso(numero, titulo, ayuda=""):
    """Encabezado de paso con número en círculo."""
    extra = f'<div class="fur-paso-ayuda">{ayuda}</div>' if ayuda else ""
    st.markdown(f'<div class="fur-paso"><span class="fur-num">{numero}</span>'
                f'<div><div class="fur-paso-titulo">{titulo}</div>{extra}</div></div>',
                unsafe_allow_html=True)


# ------------------------------------------------------------------ 1. tipo y archivo
tarjeta_inicio = st.container(border=True)
with tarjeta_inicio:
    col1, col2 = st.columns([1.1, 1.6], gap="large")
    with col1:
        paso(1, "Tipo de diagnóstico", "Plantilla FUR que se va a completar")
        tipo = st.selectbox("Tipo de diagnóstico (plantilla FUR)", list(fc.PLANTILLAS),
                            format_func=lambda k: fc.PLANTILLAS[k][0], label_visibility="collapsed")
    with col2:
        paso(2, "Documentos del estudiante",
             "Estado de avance y otros informes: psicológico, fonoaudiológico, pedagógico...")
        archivos = st.file_uploader("Suba el estado de avance y los demás informes",
                                    type=["docx", "pdf", "txt", "doc", "odt", "rtf"],
                                    accept_multiple_files=True, label_visibility="collapsed")

ruta = fc.CARPETA_PLANTILLAS / fc.PLANTILLAS[tipo][1]


@st.cache_data(show_spinner=False)
def campos_de(ruta_str, version):  # "version" renueva la memoria cuando cambia fur_core.py
    return fc.leer_campos(ruta_str)


campos = campos_de(str(ruta), os.path.getmtime(fc.__file__))

with tarjeta_inicio:
    generar = st.button("✨  Generar apartados del FUR", type="primary", disabled=not archivos,
                        use_container_width=True)
if generar:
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
    fc.completar_filas_apoyo(campos, valores, profesionales, ea)
    for c in campos:  # año actual por defecto
        if c.clave == "anio" and c.idx not in valores:
            a = str(dt.date.today().year)
            valores[c.idx] = a[2:] if fc.norm(c.etiqueta).endswith(" 20") else a
    st.session_state.update(ea=ea, propuestos=valores, tipo_generado=tipo, profesionales=profesionales,
                            doc_listo=None, doc_error=None)
    for k in [k for k in st.session_state if str(k).startswith("f_")]:
        del st.session_state[k]

if "propuestos" not in st.session_state or st.session_state.get("tipo_generado") != tipo:
    st.markdown('<div class="fur-aviso fur-aviso-ok" style="background:#f8fafc;color:#334155;border-color:#e2e8f0">'
                '👆 Elija el tipo de diagnóstico, suba el estado de avance y presione '
                '<b>Generar apartados del FUR</b>.</div>', unsafe_allow_html=True)
    st.stop()

ea = st.session_state.ea
propuestos = st.session_state.propuestos

# ------------------------------------------------------------------ resumen
textos = [c for c in campos if c.tipo == "texto"]
llenos = [c for c in textos if propuestos.get(c.idx)]
ident = [c for c in textos if c.clave]
largos = [c for c in textos if c.largo and not c.clave]
st.write("")
paso(3, "Resumen del llenado automático")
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

st.write("")
paso(4, "Revise y edite los apartados", "Puede escribir o corregir cualquier campo.")
st.markdown('<div class="fur-leyenda"><span class="fur-chip fur-chip-ok">🟢 completado automáticamente</span>'
            '<span class="fur-chip fur-chip-vacio">⚪ en blanco</span></div>', unsafe_allow_html=True)
solo_vacios = st.toggle("Mostrar solo los campos que quedaron en blanco", value=False)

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
    icono = "✅" if n_tx and n_ok == n_tx else ("📄" if n_ok else "📝")
    with st.expander(f"{icono}  {sec[:90]}  ·  {n_ok}/{n_tx} completados", expanded=False):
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

st.write("")
paso(5, "Descargar el FUR", "Revise el documento antes de firmar.")
descarga = st.container(border=True)
with descarga:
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
    st.download_button("⬇️  Descargar FUR completado (.docx)", use_container_width=True, data=fc.rellenar(ruta, valores_finales),
                       file_name=nombre_arch,
                       mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

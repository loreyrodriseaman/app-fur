# App local para completar el FUR

App web sencilla (Streamlit) que corre **solo en su computador**. Ningún dato sale a internet
(la telemetría de Streamlit está desactivada en `.streamlit/config.toml`).

## Cómo abrirla
- **Windows:** doble clic en `iniciar_windows.bat`
- **Mac:** doble clic en `iniciar_mac.command` (la primera vez: clic derecho > Abrir)

Requiere Python 3.9 o superior (https://www.python.org/downloads/). La primera vez instala
lo necesario (unos minutos); después abre al tiro. Se abre en el navegador en http://localhost:8501

## Cómo se usa
1. Elija el tipo de diagnóstico (DEA, DI, FIL, TDA, TEA, TL).
2. Suba el estado de avance. Formatos aceptados: **DOCX, DOC, PDF, TXT, ODT y RTF**, con acentos y ñ.
   - Los .doc antiguos se abren con Microsoft Word si está instalado; si no, la app los lee por su cuenta.
   - Un PDF escaneado (foto de una hoja) no se puede leer: se necesita el PDF con texto.
3. Presione **Generar apartados del FUR**.
4. Revise los campos: 🟢 = completado automáticamente, ⚪ = en blanco. Puede editar todo
   y marcar casillas. Con el interruptor "Mostrar solo los campos en blanco" ve lo que falta.
5. Presione **Descargar FUR completado (.docx)**.

## Cómo llena los campos
- **Identificación** (nombre, RUN, fecha de nacimiento, edad, curso, establecimiento, RBD,
  director/a, profesional, profesión, cargo, fono, correo, fecha): busca líneas o tablas del
  tipo `Etiqueta: valor` en el estado de avance.
- **Apartados de desarrollo**: divide el estado de avance por sus títulos (p. ej. "Avances en
  lectura", "Participación de la familia", "Sugerencias") y pone cada apartado en la pregunta
  del FUR más parecida por tema.
- Las **casillas** (SI/NO, tipo de apoyos, decisión de egreso) se marcan a mano en la app.

## Archivos
- `app.py`: la interfaz. `fur_core.py`: lectura, extracción y rellenado.
- `plantillas/`: los 6 FUR convertidos a .docx (los originales .doc siguen en la carpeta del proyecto).

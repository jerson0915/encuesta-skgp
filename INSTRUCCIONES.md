# Encuesta de actualización de datos · Aeropuerto Juan Casiano Solís (SKGP, Guapi)

Encuesta para que los funcionarios del aeropuerto, de cualquier empresa, actualicen sus datos con un enlace. No necesitan cuenta de Google.

![Portada](portada.jpg)

## Qué hay en esta carpeta

| Archivo | Para qué sirve |
|---|---|
| `apps-script/crear_encuesta_skgp.gs` | El script. `crearTodo()` crea el formulario, el Sheets y el activador. |
| `apps-script/appsscript.json` | Ajustes del proyecto: zona horaria de Bogotá. |
| `portada.jpg` | La foto que sale arriba del formulario. |

## Qué crea `crearTodo()`

1. **Un Google Form** con estas secciones:
   - Autorización de datos (Ley 1581 de 2012). Si la persona elige "No autorizo", el formulario termina ahí.
   - Datos personales.
   - Datos laborales.
   - Familia.
   - Número de hijos.
   - Una sección por hijo, hasta 8 (solo se muestran las que hacen falta).
   - Residencia.
2. **Un Google Sheets** con cuatro hojas:
   - **Tablero:** indicadores y 6 gráficas que se actualizan solas.
   - **Base:** una fila por funcionario, con su respuesta más reciente según el documento. La edad se calcula sola.
   - **Hijos:** una fila por hijo.
   - **Respuestas:** lo que Google guarda tal cual. No hay que tocarla.
3. **Un activador** que actualiza Base e Hijos cada vez que llega una respuesta.

## Pasos para ponerla en marcha

1. Abra el proyecto: en la terminal de VS Code, dentro de esta carpeta, escriba `clasp --user personal open-script`.
2. En el editor, elija la función **crearTodo** en la lista de arriba y pulse **Ejecutar**.
3. Google le pedirá permisos. Siga estos pasos:
   - Pulse **Revisar permisos** y elija su cuenta.
   - Si aparece "Google no verificó esta app", pulse **Configuración avanzada** y luego **Ir a Encuesta SKGP (no seguro)**. Es seguro porque el script es suyo.
   - Pulse **Permitir**.
4. En el **Registro de ejecución** aparece el **ENLACE PARA LOS FUNCIONARIOS**. Ese es el que se envía.

> ⚠️ **No ejecute crearTodo dos veces.** Si necesita los enlaces otra vez, ejecute **verEnlaces**.

## Probar antes de enviar

1. Abra el enlace y responda con el documento **PRUEBA01**, con datos inventados y con 2 hijos.
2. Revise el Sheets:
   - **Base:** debe tener 1 fila y la edad calculada.
   - **Hijos:** debe tener 2 filas.
   - **Tablero:** las gráficas deben mostrar los datos.
3. Para borrar la prueba, ejecute **borrarPrueba** en el editor. Esa función borra la respuesta del formulario, de la hoja Respuestas y de Base e Hijos.

## Otras funciones

- **actualizarBase:** vuelve a armar Base e Hijos a mano. No duplica nada.
- **verEnlaces:** muestra el enlace para los funcionarios, el de editar el formulario y el del Sheets.

## Si hay que empezar de cero

1. En el editor, entre a **Configuración del proyecto** (la rueda dentada). En **Propiedades del script**, borre `FORM_ID`, `SHEET_ID`, `IDS` y `ENLACE`.
2. En Google Drive, borre el formulario y el Sheets viejos.
3. Ejecute **crearTodo** otra vez.

## Cambios que se pueden hacer antes de crearTodo

Al inicio del script, en la **SECCIÓN 1 · AJUSTES**, puede cambiar:
- La lista de **EMPRESAS**. El formulario agrega también la opción "Otro".
- **RESPONSABLE_DATOS**, el nombre de quien cuida los datos en la autorización.
- Los **MUNICIPIOS** y los **TIPOS_DOCUMENTO**.

## Foto de portada

Google no deja que un script cambie la imagen de encabezado del tema del formulario. Por eso la foto se pone como primer elemento del formulario.

Si además la quiere como encabezado:
1. Abra el formulario y pulse el ícono de la paleta (**Personalizar tema**).
2. En **Encabezado**, elija **Elegir imagen** y suba `portada.jpg`.

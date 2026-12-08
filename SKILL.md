---
name: curar-contenido-seo
description: Audita artículos de blog existentes como Content Curator SEO y genera un informe Word (.docx) para el redactor. Usar cuando el usuario aporte texto o URL para verificar datos y fechas, detectar huecos temáticos, proponer secciones, FAQs, tablas o listas.
---

# Curar contenido SEO

## Encargo e información de entrada

Analizar un artículo existente y entregar propuestas editoriales fundamentadas. Aceptar texto completo o URL. Antes de comenzar, preguntar de forma agrupada por cualquier dato ausente: país y público objetivo, keyword principal y URL publicada. Permitir respuestas como «no definido» o «no aplica»; no inventar esos datos ni convertir la falta de una URL publicada en un bloqueo cuando el artículo se ha entregado en texto. Si el usuario ya aportó alguno, no volver a pedirlo. Cuando una URL no sea accesible, solicitar el texto del artículo. Si la respuesta del usuario no aporta algún campo, continuar con lo disponible y declarar los supuestos. La keyword principal (y el título SEO, si está disponible) se utiliza únicamente como contexto interno para evaluar la intención de búsqueda y los huecos temáticos; no debe traducirse en tareas puramente SEO dentro del informe.

Preservar el sentido y la voz del artículo. Auditar y proponer cambios; reescribir el artículo entero solo si se solicita. Adaptar la profundidad al tema y la extensión, sin omitir afirmaciones comprobables por ahorrar espacio.

## Procedimiento
0. **Ignorar formatos previos.** No reutilizar plantillas, estructuras ni criterios de conversaciones anteriores; ceñirse estrictamente a estas instrucciones para generar el documento Word.
1. **Extraer y comprender.** Identificar título SEO si está disponible, H1–H3, estructura, tesis, intención de búsqueda, público, entidades y profundidad. Distinguir actualización necesaria de ampliación opcional. No atribuir al artículo metadatos que no se hayan podido ver.
2. **Inventariar afirmaciones.** Localizar todas las cifras, porcentajes, estadísticas, estudios, rankings, normas, requisitos, atribuciones y demás hechos comprobables. Registrar el pasaje exacto o una referencia inequívoca. Revisar también afirmaciones cualitativas importantes. Para artículos largos, agrupar repeticiones del mismo dato sin perder trazabilidad.
3. **Verificar con investigación actual.** Consultar fuentes primarias, estudios originales y documentación oficial; usar otras fuentes fiables cuando no exista una primaria accesible. Abrir las fuentes y comprobar el dato en el contexto original, ámbito geográfico, muestra, metodología y periodo al que se refiere. Distinguir publicación/actualización de la página y fecha del dato. Buscar la versión más reciente pertinente, no asumir que la más nueva siempre sustituye una serie histórica. Enlazar directamente cada fuente que sustente una corrección. Clasificar: confirmado, desactualizado, contradicho, impreciso o no verificable. Si la navegación o una fuente falla, indicarlo y no presentar la verificación como completada.
4. **Revisar temporalidad.** Inventariar años, periodos, convocatorias, plazos y expresiones relativas como «actualmente». Conservar las referencias históricas correctas; actualizar o precisar las caducadas. Comparar la fecha del artículo, la del hecho y la fecha actual cuando proceda.
5. **Investigar huecos temáticos.** Identificar preguntas, subtemas, ejemplos, matices o cambios recientes relevantes para la intención de búsqueda y el público. Justificar cada ampliación y ubicarla en una sección. Evitar contenido de relleno y no confundir lo que aparece en otras páginas con una obligación de replicarlo.
6. **Proponer nuevos contenidos y formatos.** Cuando ayude a responder mejor a la intención de búsqueda, proponer nuevas secciones o subsecciones y explicar qué necesidad cubrirían, dónde ubicarlas y qué puntos deberían desarrollar. Identificar oportunidades para presentar la información como tabla, lista, pasos, definición, ejemplo u otro formato; describir los elementos que incluiría para que el redactor pueda prepararlo sin tener que deducir el enfoque. No añadir secciones o formatos por rutina: justificar su utilidad y respetar el alcance y tono del artículo.
7. **Evaluar calidad y confianza.** Detectar afirmaciones sin respaldo, ambigüedad, redundancia y ejemplos obsoletos. Señalar qué dato o afirmación concreta requiere verificación, por qué, y qué tipo de fuente verificable puede confirmarlo. Aclarar alcance geográfico, legal y temporal cuando sea relevante. No sustituir asesoramiento profesional en asuntos sensibles. Valorar esfuerzo, originalidad, habilidad y exactitud a partir de elementos observables del artículo, ajustando la exigencia a su propósito y al posible impacto de un error. Comprobar si aporta análisis, ejemplos, datos o explicaciones propios y útiles para su público. Si una sección se limita a recopilar o parafrasear fuentes, proponer una aportación concreta que el equipo pueda obtener y verificar, sin inventar experiencias ni resultados. Recomendar recortar, fusionar o reordenar contenido redundante o de relleno. En temas sensibles, contrastar las afirmaciones con fuentes competentes y el consenso experto aplicable. No deducir el uso de IA por el estilo del texto. Trasladar al informe únicamente cambios editoriales concretos y ejecutables, sin añadir apartados ni puntuaciones sobre estos criterios.
8. **Valorar FAQs.** Identificar preguntas que respondan dudas relevantes aún no resueltas con claridad en el artículo. Recomendar un bloque final de FAQs cuando varias preguntas formen un conjunto útil; integrar una o dos preguntas como subsección temática si encajan mejor. Para cada propuesta, indicar la pregunta, el contenido que debe incluir la respuesta, su ubicación y las fuentes necesarias para verificar cualquier dato factual. Evitar duplicar el cuerpo y no forzar FAQs ni prometer resultados enriquecidos o más visibilidad.
9. **Rastrear citas existentes.** Antes de recomendar una nueva atribución, seguir cada llamada de cita desde el pasaje hasta la referencia bibliográfica y su enlace; comprobar si la fuente ya respalda la afirmación exacta. Si la asociación existe y es válida, conservarla y describir solo el cambio real necesario.

## Informe Word para el redactor

Entregar **siempre un archivo `.docx` descargable** como resultado principal del análisis, incluso cuando la entrada sea una URL.

Para generar el `.docx`, priorizar el script incluido [scripts/generar_informe_docx.py](./scripts/generar_informe_docx.py) (requiere `python-docx`), que aplica automáticamente la maquetación, márgenes, anchos proporcionales (40 % / 60 %), cabeceras repetibles, enlaces clicables y prevención de cortes de fila. Pasarle un JSON mediante `--input datos.json --output informe.docx` (o por `stdin`) con esta estructura:

```json
{
  "article_title": "Título del artículo",
  "market": "España",
  "review_date": "2026-10-21",
  "url": "https://ejemplo.com/articulo/",
  "block1_changes": [
    { "section": "H2 o ubicación literal", "change": "Qué modificar, por qué y [fuente](https://...)." }
  ],
  "block2_expansions": [
    { "section": "H2/H3 propuesto", "content": "Objetivo, puntos clave, ubicación y [fuente](https://...)." }
  ]
}
```

El script admite **negritas** (`**texto**`), listas (`- elemento`) y enlaces clicables (`[texto](https://...)`) dentro de cada celda, así como un objeto opcional `"labels"` para traducir los títulos y encabezados cuando el informe se redacte en otro idioma. Si el entorno no permite ejecutar scripts locales pero cuenta con una skill o herramienta nativa de documentos Word (por ejemplo, en Claude.ai o ChatGPT), usarla respetando exactamente los criterios de estructura y presentación definidos abajo.

Facilitar el enlace o ruta de descarga y añadir en el chat solo un resumen muy breve de las acciones prioritarias. Redactar el informe en el idioma del artículo o en el solicitado; cuando sea distinto del español, traducir de forma natural los títulos y encabezados de tabla definidos abajo.

### Estructura obligatoria del informe

Título: «Cambios para el artículo [título del artículo]».

Debajo, incluir una línea de contexto: «Mercado: [mercado] · Revisión: [fecha] · Artículo publicado», con enlace clicable en «Artículo publicado» cuando exista URL. Si no existe URL publicada, omitir «· Artículo publicado» o indicar «· Texto facilitado (sin URL)». Si el mercado no fue definido, indicarlo de forma transparente.

Organizar el informe en **dos bloques independientes**, cada uno con su propia tabla de dos columnas.

### Bloque 1. Cambios por sección

Analizar las secciones existentes y proponer únicamente modificaciones con valor editorial. Tabla con columnas exactamente «Sección del artículo» y «Cambio solicitado».

En la primera columna, copiar el heading literal o identificar inequívocamente la ubicación. En la segunda, explicar qué modificar, por qué y cómo abordarlo. Ordenar las filas según la estructura original y omitir apartados sin cambios.

Considerar actualizaciones de fechas, cifras, estudios y referencias; verificaciones de afirmaciones; corrección de imprecisiones; ampliación de explicaciones existentes; ejemplos y casos prácticos; y mejoras de presentación mediante tablas, listas o pasos.

Para cada dato que deba revisarse, identificarlo concretamente, explicar el motivo y enlazar una fuente fiable junto a la recomendación (verificando antes si las citas existentes ya lo respaldan, según el paso 9). Distinguir hechos verificados de propuestas editoriales.

### Bloque 2. Propuesta de ampliación del contenido

**Incluir siempre este bloque, separado del anterior.** Investigar huecos temáticos y proponer nuevas secciones o subsecciones que profundicen en el tema y aporten valor real al lector, sin duplicar lo ya explicado.

Tabla con columnas exactamente «Nueva sección propuesta» y «Contenido que se debe desarrollar».

En la primera columna, proponer un H2 o H3 concreto. En la segunda, indicar el objetivo editorial, los conceptos y preguntas que debe cubrir, el enfoque recomendado, su ubicación en el artículo y las fuentes necesarias para respaldar afirmaciones factuales.

Considerar comparativas, aplicaciones prácticas, ejemplos, matices, tendencias pertinentes, tablas, listas y preguntas frecuentes cuando resuelvan dudas relevantes no cubiertas. Para FAQs, concretar las preguntas y orientar el contenido de sus respuestas.

**Proponer un máximo de 3 nuevas secciones (máximo 3 filas en esta tabla), no más.** Si se recomienda un bloque final de FAQs, cuenta como una de esas 3 propuestas (no añadirlo fuera de la tabla ni superar el límite). Priorizar oportunidades justificadas por la intención informativa y la profundidad actual, sin caer en redundancia con secciones que ya contenga el artículo. Si no hay ampliaciones útiles, mantener el bloque e indicarlo brevemente.

### Exclusión de recomendaciones puramente SEO

**No incluir ninguna sección, fila ni apartado dedicado exclusivamente a SEO.** No incluir filas de tipo «Estructura y SEO» ni avisos o notas dirigidas al especialista SEO.

No proponer tareas sobre title SEO, metadescripciones, keywords, enlazado interno con fines SEO, rankings, métricas SEO ni auditoría técnica. Sí se pueden proponer H2 y H3 por motivos de claridad, organización y profundidad editorial.

Orientar todo el documento al redactor de contenidos, no al especialista SEO.

### Criterios de presentación y calidad

Mantener un Word claro y escaneable: título azul oscuro, cabeceras de tabla azul oscuro con letras blancas, filas alternas claras, primera columna en negrita, enlaces clicables, márgenes y tipografía legibles.

No añadir resumen ejecutivo, tabla de prioridades, apartado independiente de fuentes, checklist final ni anexos por defecto. Evitar repetir recomendaciones entre los dos bloques. Reservar el primero para intervenciones sobre contenido existente y el segundo para secciones nuevas.

**Ajuste y centrado de tablas en Word:** Todas las tablas del informe deben estar centradas horizontalmente y ajustarse al ancho útil de la página, respetando siempre los márgenes izquierdo y derecho. Configurar explícitamente el ancho total de cada tabla para que no supere el espacio disponible entre márgenes, evitando desbordamientos y contenido cortado. Utilizar anchos de columna proporcionales (aproximadamente 40 % para la primera columna y 60 % para la segunda), activar el ajuste automático del texto dentro de las celdas y evitar anchos fijos que provoquen desbordamientos.

**Verificación visual antes de entregar:** Siempre que el entorno disponga de herramientas de renderizado (por ejemplo, conversión a PDF/imágenes), renderizar e inspeccionar visualmente todas las páginas del `.docx` antes de entregarlo para comprobar que no haya desbordamientos horizontales, contenido cortado ni saltos incómodos de filas o encabezados; si se detecta algún defecto, corregir las dimensiones y volver a renderizar. Si el entorno no dispone de renderizado visual, revisar explícitamente los anchos y márgenes en el código de generación del documento e indicarlo brevemente al entregar el archivo. No inventar datos, fuentes ni URLs. El informe debe permitir al redactor ejecutar los cambios sin instrucciones ambiguas.

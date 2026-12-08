# Curar contenido SEO (`curar-contenido-seo`)

Skill abierta para agentes y asistentes de IA que audita artículos de blog existentes como un **Content Curator especializado en SEO** y genera un **informe Word (`.docx`) descargable y ejecutable para redactores**.

Compatible con **Google Antigravity**, **Claude (Claude Code y Claude.ai)**, **ChatGPT / Codex** y **Gemini (Gems y CLI)**.

📖 Guía completa sobre el marco editorial y los 4 criterios de calidad de Google en: [seoalex.es/blog/curacion-contenido-seo/](https://seoalex.es/blog/curacion-contenido-seo/)

---

## ¿Qué hace esta Skill?

En lugar de reescribir un artículo entero (perdiendo la voz original o introduciendo alucinaciones), la skill sigue un procedimiento estructurado en 9 pasos:

1. Extrae estructura (H1–H3), intención de búsqueda, público objetivo y entidades.
2. Inventaria todas las afirmaciones comprobables (cifras, estudios, normativas, plazos y referencias temporales).
3. Contrasta cada dato contra fuentes primarias y documentación oficial, clasificándolo como *confirmado*, *desactualizado*, *contradicho*, *impreciso* o *no verificable*.
4. Detecta huecos temáticos (*content gaps*), oportunidades de formato (tablas, listas, pasos, ejemplos) y preguntas frecuentes (FAQs) realmente útiles.
5. Genera un **informe Word (`.docx`)** orientado exclusivamente al redactor, dividido en dos tablas independientes:
   - **Bloque 1. Cambios por sección:** intervenciones concretas sobre encabezados existentes con fuentes enlazadas.
   - **Bloque 2. Propuesta de ampliación del contenido:** un máximo de 3 nuevas secciones (H2/H3 o bloque de FAQs) justificadas por la intención de búsqueda.

---

## Estructura del repositorio

```text
curar-contenido-seo/
├── SKILL.md                          # Instrucciones maestras (estándar abierto Agent Skills)
├── scripts/
│   └── generar_informe_docx.py       # Generador determinista del informe Word (.docx)
├── agents/
│   └── openai.yaml                   # Metadatos de interfaz para ChatGPT y Codex
├── assets/
│   └── icon.svg                      # Icono de la skill
├── README.md
└── LICENSE
```

---

## Cómo instalarla y usarla

### 1. Google Antigravity

**Opción rápida (CLI):**
```bash
npx skills add alexromeroSEO/curar-contenido-seo --agent antigravity
```

**Opción manual (workspace o global):**
Clona el repositorio dentro de `.agents/skills/` en tu proyecto (o en `~/.agents/skills/` para usarlo en todos tus proyectos):
```bash
git clone https://github.com/alexromeroSEO/curar-contenido-seo.git .agents/skills/curar-contenido-seo
```

### 2. Claude (Claude Code y Claude.ai)

**En Claude Code (CLI / IDE):**
```bash
npx skills add alexromeroSEO/curar-contenido-seo --agent claude-code
```
O manualmente en `.claude/skills/curar-contenido-seo/` (proyecto) o `~/.claude/skills/curar-contenido-seo/` (global):
```bash
git clone https://github.com/alexromeroSEO/curar-contenido-seo.git ~/.claude/skills/curar-contenido-seo
```

**En Claude.ai (Web):**
1. Descarga el paquete `.zip` desde **Code → Download ZIP** (o mediante este [enlace directo al ZIP](https://github.com/alexromeroSEO/curar-contenido-seo/archive/refs/heads/main.zip)).
2. Ve a **Settings → Capabilities / Skills → Upload skill** y sube el `.zip`.
3. *Alternativa sin suscripción con Skills:* crea un **Proyecto** en Claude.ai y añade [`SKILL.md`](./SKILL.md) en las instrucciones del proyecto.

### 3. ChatGPT y Codex

**En ChatGPT (Web / Desktop):**
- **Con Skills activadas:** descarga el `.zip` desde **Code → Download ZIP** ([enlace directo](https://github.com/alexromeroSEO/curar-contenido-seo/archive/refs/heads/main.zip)) y súbelo desde **Skills → Create → Upload**. Incluye `agents/openai.yaml` y `assets/icon.svg` configurados para su interfaz.
- **Con Proyectos o Custom GPTs:** descarga [`SKILL.md`](./SKILL.md), súbelo como archivo de conocimiento y añade en las instrucciones: *«Sigue estrictamente el procedimiento y el formato definidos en `SKILL.md`»*. Asegúrate de activar **Búsqueda web** e **Intérprete de código**.

**En Codex CLI:**
```bash
npx skills add alexromeroSEO/curar-contenido-seo
```

### 4. Gemini (Web / Gems y Gemini CLI)

**En Gemini Web (Gems):**
1. Descarga [`SKILL.md`](./SKILL.md) (o copia su contenido en bruto desde el botón *Raw* de GitHub).
2. Crea un nuevo **Gem** en Gemini.
3. Sube `SKILL.md` en la sección de **Conocimiento / Archivos** (o pega sus instrucciones) e indica al Gem que siga estrictamente ese procedimiento.

**En Gemini CLI:**
```bash
git clone https://github.com/alexromeroSEO/curar-contenido-seo.git .agents/skills/curar-contenido-seo
```

---

## Requisito para generar el `.docx` en entornos locales

En entornos locales con terminal (Google Antigravity, Claude Code, Codex CLI o Gemini CLI), la skill incluye [`scripts/generar_informe_docx.py`](./scripts/generar_informe_docx.py) para maquetar el informe Word con márgenes, anchos proporcionales (40 % / 60 %), cabeceras repetibles y enlaces clicables de forma consistente.

Solo requiere Python 3.9+ y `python-docx`:
```bash
pip install python-docx
```

---

## Ejemplo de uso

Una vez instalada, puedes invocarla aportando la URL publicada o el texto completo del artículo:

```text
Usa la skill curar-contenido-seo para auditar este artículo y preparar el informe Word de curación editorial: https://tudominio.com/blog/articulo-a-revisar/
```

Si falta algún dato de contexto (país/mercado, público objetivo, keyword principal o URL), el asistente te lo preguntará de forma agrupada antes de empezar.

---

## Licencia

Distribuido bajo licencia [MIT](./LICENSE). Creado por [Alex Romero López](https://seoalex.es/).

# xltidy

A harness that helps an AI agent turn hard-to-read Excel files into tidy tables. The output is Python code that transforms the file without AI.

**Status:** early development. It cannot read files yet.

> **Security warning:** xltidy runs code written by an AI model that has read your file. A crafted file could try to manipulate the model. Recipes run inside Docker to limit the damage, but this reduces the risk and does not remove it. Small local models may be easier to manipulate. Review a recipe before trusting it.

## Español

Harness que ayuda a un agente de IA a convertir Excel difíciles en tablas tidy. El resultado es código Python que transforma el archivo sin IA.

**Estado:** desarrollo inicial. Todavía no lee archivos.

> **Aviso de seguridad:** xltidy ejecuta código escrito por un modelo de IA que leyó tu archivo. Un archivo preparado podría intentar manipular al modelo. Las recetas corren dentro de Docker para limitar el daño, pero eso reduce el riesgo y no lo elimina. Los modelos locales pequeños pueden ser más fáciles de manipular. Revisa una receta antes de confiar en ella.

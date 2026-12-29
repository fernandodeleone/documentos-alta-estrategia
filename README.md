# documentos-alta-estrategia

Documentos y material de trabajo de Alta Estrategia, Formación y Consultoría.

## libro/ · LinkedIn para tomadores de decisiones

- `fuente/`: texto fuente del libro (Markdown). `guia_v22.md` es la versión vigente; `guia_v20.md`/`guia_v21.md` se conservan como referencia de versiones anteriores.
- `scripts/`: generadores del libro en .docx (`build_book_v20.py`, `build_book_v21.py`, `build_book_v22.py`), paginación del índice (`pagemap.py`) y metadatos del índice (`toc_meta.json`). Las rutas de entrada y salida están fijadas a la carpeta de trabajo original; ajústalas antes de ejecutarlas.
- `imagenes/`: las cuatro imágenes de apoyo ya insertadas en el libro (mapa de tácticas `mapa_tacticas_v2.png`, diagrama de decisión, flujo semanal y esquema del perfil), más `mapa_tacticas.png` (versión anterior, con números de táctica desactualizados) y el briefing usado para su rediseño.
- `entregables/`: el libro en .docx y .pdf. `v22` es la versión vigente; `v20`/`v21` se conservan como referencia.
- `referencia/`: diagnóstico y propuesta de maquetación en Markdown.

### Imágenes insertadas (vigentes desde la versión 21)

| Imagen | Va en | Figura |
|---|---|---|
| `mapa_tacticas_v2.png` | 1. Introducción, antes del Autodiagnóstico | Figura 1 |
| `diagrama_decision.png` | 2. Autodiagnóstico, después de las 5 preguntas | Figura 2 |
| `esquema_perfil.png` | 3. Fase 1, táctica 1 | Figura 3 |
| `flujo_semana.png` | 9. Herramientas, rutina y tablero de implementación | Figura 4 |

### Cambios en la versión 22

- Se eliminaron los saltos de página forzados (uno por táctica y uno por cada Anexo) que producían páginas en blanco; se reemplazaron por un separador visual fino. El libro pasó de 105 a 92-93 páginas, todas con contenido.
- La Fase 5 del checklist imprimible (tácticas 47-50) ahora se mantiene unida en una sola página.
- El glosario se amplió de 10 a 26 términos, todos verificados contra el texto del libro.
- Se redactó la sección "Sobre el autor"; el Prólogo se dejó en blanco (solo el título, sin texto de marcador) y el ISBN sigue pendiente de asignación por la agencia nacional correspondiente.

Las versiones anteriores del libro (anteriores a v20) no están en el repositorio.

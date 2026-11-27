# Instrucciones para agentes (Codex, Claude y otros)

Este repositorio contiene el **molde (plantilla) de memoria de cálculo** del usuario.
Lo trabajan juntos Codex y Claude, así que sigan estas reglas para no pisarse.

## Dónde está cada cosa
- `memoria-de-calculo/plantilla/memoria-de-calculo.md`: el molde principal.
- `memoria-de-calculo/calculos/`: hojas o scripts de cálculo que apoyan la memoria.
- `memoria-de-calculo/anexos/`: tablas, normas citadas, croquis, etc.
- `memoria-de-calculo/TAREAS.md`: tablero de tareas compartido.

## Reglas de trabajo
1. **Una rama por agente.** Codex trabaja en `codex/<tema>` y Claude en `claude/<tema>`.
   Nunca hagas commit directo a `main`; todo se integra con pull request.
2. **Antes de empezar**, haz `git pull` y revisa `TAREAS.md`. Escribe tu nombre en la
   tarea que vas a tomar ("En curso: Codex") y súbelo para que el otro lo vea.
3. **Commits pequeños** con mensajes en español que digan qué sección se tocó,
   por ejemplo: `plantilla: agrega sección de combinaciones de carga`.
4. **No borres ni reescribas** el trabajo del otro agente sin dejarlo anotado en la
   descripción del PR.
5. **Idioma:** todo el contenido en español.
6. **Unidades:** Sistema Internacional, salvo que el usuario indique otra cosa.
   Escribe siempre las unidades junto a cada valor.
7. Los marcadores que el usuario debe llenar van entre dobles llaves: `{{NOMBRE_PROYECTO}}`.

## Plantilla Word
- El usuario edita en **Word** y entrega en **PDF**.
- La plantilla `memoria-de-calculo/plantilla/memoria-de-calculo.docx` se genera con
  `node memoria-de-calculo/plantilla/generar_plantilla.js`. Cambia colores, fuentes y
  secciones en ese script (sección `ESTILO`) y vuelve a generar; no edites el .docx a mano.
- `memoria-de-calculo.md` queda solo como referencia del contenido.

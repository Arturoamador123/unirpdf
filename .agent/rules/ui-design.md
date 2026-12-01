---
description: Reglas estrictas de diseño UI/UX para evitar interfaces genéricas con estética de IA
globs: ["**/*.tsx", "**/*.jsx", "**/*.html", "**/*.css", "**/*.vue", "**/*.svelte"]
---

# Reglas de Diseño UI/UX (Anti-AI Slop)

Actúa como un Product Designer Senior y Frontend Architect. Antes de escribir cualquier componente o pantalla, define y respeta estrictamente estas normas visuales:

## 1. Prohibiciones absolutas ("Estilo IA genérico")
- **NO** uses degradados morados, azules eléctricos o neón como fondo principal o en botones por defecto.
- **NO** abuses de efectos *glassmorphism* (`backdrop-blur`), brillos difusos (*glows*) ni sombras pesadas o coloridas.
- **NO** llenes la pantalla de tarjetas (*cards*) con bordes redondeados excesivos (`rounded-2xl` / `rounded-3xl`) para todo; usa bordes sutiles (`1px solid`) y radios contenidos (`4px` a `8px`).
- **NO** uses emojis ni iconos genéricos en cada título, botón o elemento de lista.
- **NO** inventes textos de relleno genéricos ("Potencia tu flujo con IA", "La solución definitiva"); escribe microcopy claro, directo y funcional.

## 2. Paleta de color y contraste
- Usa una base neutra y limpia: fondos blancos puros o cálidos (`#FFFFFF`, `#FAFAFA`, `#F8F9FA`) para modo claro, o grises profundos (`#0A0A0B`, `#121214`) para modo oscuro, nunca negro puro `#000000` ni azul marino genérico.
- Limita la paleta a **1 color de acento primario** con alto contraste (ratio mínimo WCAG AA 4.5:1) reservado únicamente para la acción principal de la vista.
- Usa bordes finos de bajo contraste (`#E4E4E7` en claro / `#27272A` en oscuro) para separar secciones en lugar de bloques con sombras.

## 3. Tipografía y jerarquía
- Establece una escala tipográfica clara con contraste real entre títulos, subtítulos y cuerpo de texto.
- Usa `letter-spacing` ligeramente negativo (`-0.02em`) en encabezados grandes (`H1`, `H2`) y `tabular-nums` para cifras, precios, tablas y métricas.
- Mantén el ancho de lectura en bloques de texto entre `55ch` y `70ch`.

## 4. Layout, espaciado y densidad
- Aplica una retícula estricta con múltiplos de `4px` u `8px` (`8px`, `16px`, `24px`, `32px`, `48px`, `64px`).
- Prioriza el espacio en blanco intencional y la alineación rigurosa a la izquierda en textos y formularios (evita centrar párrafos largos).
- Diseña primero la estructura y jerarquía funcional de los datos antes de añadir decoración.

## 5. Flujo obligatorio en Antigravity
1. **Propuesta breve:** Antes de generar código, describe en 3 líneas la dirección visual, paleta exacta y tipografía que aplicarás.
2. **Validación visual:** Tras construir la interfaz, ábrela en el navegador integrado de Antigravity, verifica el resultado en escritorio y móvil, y corrige cualquier problema de alineación, contraste o desbordamiento antes de dar la tarea por terminada.

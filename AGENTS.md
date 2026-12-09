---
description: Flujo universal de desarrollo asistido por IA en 3 etapas con KISS y SSOT (portable entre CLIs y tecnologías).
---

# Flujo Universal de Desarrollo (KISS + SSOT + 3 Etapas)

Aplicar esta guía en todos los proyectos de software y automatización, sin importar lenguaje, framework o CLI:

## 0. Principios Base (KISS + SSOT)
- **KISS:** Preferir soluciones simples, funciones pequeñas y cambios mínimos sin sobre-ingeniería.
- **SSOT:** Mantener una única fuente de verdad por cada dato, regla o contrato; no duplicar lógica ni configuraciones en múltiples archivos.

## 1. Features nuevas o cambios delicados (evitar bugs desde el inicio)
- **Paso 1 — Aclarar bordes (`/grill-me` en Antigravity):** Antes de escribir código en requerimientos ambiguos o de alto impacto, hacer preguntas puntuales para cerrar casos borde, manejo de errores, idempotencia y criterios de aceptación.
- **Paso 2 — Trazar la ruta (`/plan` en Antigravity):** Presentar archivos exactos a modificar, cambios de contrato y tests de regresión antes de editar; esperar aprobación explícita antes de implementar.
- **Paso 3 — Implementar y verificar:** Aplicar el cambio mínimo acordado y verificarlo ejecutando la suite real de pruebas y chequeos de salud.

## 2. Bugs difíciles, refactors multi-módulo o listas cerradas
- Para análisis profundo de concurrencia o estado: usar enfoque exhaustivo (`/boost` en Antigravity).
- Para cambios en varios módulos independientes a la vez: dividir por módulo con contratos claros (`/teamwork` en Antigravity).
- Para listas cerradas de hallazgos: reproducir con test, corregir y verificar todos los tests uno por uno (`/goal` en Antigravity).

## 3. Calidad entre sesiones
- Compactar o abrir sesión limpia cuando el historial crezca o cambie de fase (`/compact` en Antigravity).
- Consolidar reglas reutilizables en un único archivo global en lugar de repetir instrucciones (`/learn` en Antigravity).

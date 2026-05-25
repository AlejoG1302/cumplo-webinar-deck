# EV2 Inbound Marketing III — Cumplo Webinar

## Caso
Cumplo Inversionistas — Webinar "Tu primera inversión en Cumplo" como lead magnet para convertir registrados latentes (171 de EV1) en primeros inversores + atraer top-funnel nuevo.

## Entregables

| Archivo | Qué es | Cómo se genera |
|---|---|---|
| `Informe_EV2_Webinar_Cumplo.docx` | Informe formal 5 pgs (entregable evaluado) | `npm run informe` |
| `Lead_Magnet_Guia_2026.docx` | PDF descargable 8-10 pgs (lead magnet pre-webinar) | `npm run leadmagnet` |
| `presentacion_deck.html` | Deck navegable horizontal (reveal.js) para defensa | abrir directo en navegador |
| `dashboard_kpis.html` | Dashboard analítico standalone con KPIs simulados | abrir directo en navegador |
| `simulacion_webinar.xlsx` | Sábana Excel con embudo + atribución + cohortes | `npm run xlsx` |

## Setup
```bash
npm install
npm run all
```

## Estructura del informe (apartados pauta)
1. Introducción y contexto de campaña
2. Diseño del webinar (concepto + lead magnet + identidad visual)
3. Guion y estructura narrativa
4. Plan de difusión y segmentación
5. Informe analítico (dashboards + métricas + modelo atribución U-shaped 40-20-40)
6. Interpretación y conclusiones

## Modelo de atribución elegido
**U-shaped (40-20-40)** — porque el journey real Ad → Lead Magnet → Inscripción → Webinar → Inversor tiene dos picos críticos (primer-touch ad y last-touch CTA post-webinar) con tramo intermedio de nutrición. Documentado en informe sección 5.

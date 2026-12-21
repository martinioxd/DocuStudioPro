"""Offline/manual generation: blueprints, blank docs and default sheets."""

from __future__ import annotations

import re
from dataclasses import replace
from datetime import date
from typing import Any

from core.models import (
    Brief,
    ChartSpec,
    DocumentModel,
    Section,
    SheetModel,
    TableData,
)
from core.ai.prompts import TONE_LABELS, template_kind_from_path

# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------


def _capitalize(text: str) -> str:
    text = (text or "").strip()
    return text[:1].upper() + text[1:] if text else text


def _today_es() -> str:
    months = [
        "enero", "febrero", "marzo", "abril", "mayo", "junio",
        "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre",
    ]
    today = date.today()
    return f"{today.day} de {months[today.month - 1]} de {today.year}"


def _next_months(count: int) -> list[str]:
    names = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
    today = date.today()
    year, month = today.year, today.month
    result: list[str] = []
    for _ in range(count):
        result.append(f"{names[month - 1]} {year}")
        month += 1
        if month > 12:
            month = 1
            year += 1
    return result


def _by_tone(simple: Any, ejecutivo: Any, natural: Any, persuasivo: Any) -> dict[str, Any]:
    return {"simple": simple, "ejecutivo": ejecutivo, "natural": natural, "persuasivo": persuasivo}


def _all(value: Any) -> dict[str, Any]:
    return {"simple": value, "ejecutivo": value, "natural": value, "persuasivo": value}


def _fmt(template: str, brief: Brief) -> str:
    fields = {
        "topic": brief.topic.strip() or "el proyecto",
        "audience": brief.audience.strip() or "tu equipo",
        "objective": brief.objective.strip() or "pasar de la idea a resultados medibles",
    }
    try:
        return template.format(**fields)
    except (KeyError, IndexError, ValueError):
        return template


def _cover_subtitle(tone: str) -> str:
    return {
        "simple": "Lo esencial, sin rodeos.",
        "ejecutivo": "Diagnóstico, propuesta y próximos pasos.",
        "natural": "Una conversación práctica sobre el siguiente paso.",
        "persuasivo": "Una oportunidad concreta y un plan para aprovecharla.",
    }.get(tone, "Diagnóstico, propuesta y próximos pasos.")


def _split_sentences(text: str) -> list[str]:
    parts = re.split(r"(?<=[.!?])\s+|\n+", (text or "").strip())
    return [p.strip() for p in parts if p and p.strip()]


def _default_title(brief: Brief) -> str:
    topic = brief.topic.strip() or "Documento ejecutivo"
    if brief.focus == "report":
        return f"{topic} · Informe ejecutivo"
    if brief.focus == "spreadsheet":
        return f"{topic} · Modelo financiero"
    return topic


# ---------------------------------------------------------------------------
# Plantillas locales por tono
# ---------------------------------------------------------------------------

_BLUEPRINTS: dict[str, dict[str, Any]] = {
    "retos": {
        "kind": "content",
        "titles": _by_tone("El reto, en claro", "El coste de no actuar", "Lo que está pasando", "Cada mes sin actuar cuesta dinero"),
        "bullets": _by_tone(
            ["Hoy se pierde tiempo y dinero", "Las tareas manuales frenan el avance", "Se necesita una solución práctica"],
            ["Procesos manuales elevan el coste operativo", "La información llega tarde a dirección", "Cada mes sin plan cuesta margen"],
            ["Se dedica demasiado tiempo a tareas repetitivas", "Los datos no siempre están a mano", "Se puede resolver de forma sencilla"],
            ["Se pierden horas en tareas repetitivas", "Los errores manuales reducen el margen", "La solución puede empezar en semanas"],
        ),
        "body": _by_tone(
            "El punto de partida es claro: hoy sobran tareas manuales y faltan datos a tiempo. Este documento se dirige a {audience} con un objetivo concreto: {objective}.",
            "Los procesos manuales consumen horas que no generan valor y retrasan las decisiones. El coste de mantenerlos se nota en el margen y en la velocidad de respuesta. Este informe dirige a {audience} hacia un objetivo concreto: {objective}.",
            "Seguro que lo notas cada semana: se va demasiado tiempo en tareas repetitivas y los datos llegan tarde. No es un problema de esfuerzo, sino de cómo están organizadas las cosas. Aquí tienes una forma sencilla de ordenarlo y avanzar hacia este objetivo: {objective}.",
            "Cada mes que se mantiene el proceso actual se pierden horas, margen y oportunidades. {audience} no necesita más herramientas: necesita un plan corto que empiece a dar resultados en semanas. El objetivo es claro: {objective}.",
        ),
        "callout": _by_tone("El problema se entiende en una frase.", "El statu quo tiene un coste medible.", "Ponerle nombre al problema ya es avanzar.", "Esperar también cuesta dinero."),
        "notes": _by_tone(
            "Empieza con un ejemplo concreto de {audience}: cuántas horas se pierden o cuántos errores aparecen al mes. Enlaza ese coste con el objetivo: {objective}.",
            "Abre con el coste del statu quo en cifras (horas, errores o ventas perdidas). Conecta ese dato con el objetivo del documento: {objective}.",
            "Pon un ejemplo real de lo que pasa cada semana, mejor si sale de {audience}, antes de hablar de la solución.",
            "Habla del coste de esperar y haz una pausa después. El objetivo ({objective}) debe sonar alcanzable, no lejano.",
        ),
    },
    "propuesta": {
        "kind": "content",
        "titles": _by_tone("Una solución directa", "Una propuesta para acelerar resultados", "Cómo lo resolvemos", "La forma más rápida de lograrlo"),
        "bullets": _by_tone(
            ["Un solo lugar para todo", "Menos pasos, menos errores", "Resultados visibles desde el primer día"],
            ["Unificar datos y decisiones en una plataforma", "Automatizar lo repetitivo para liberar equipos", "Medir avances con indicadores compartidos"],
            ["Todo queda ordenado en un mismo sitio", "El equipo dedica tiempo a lo importante", "Se ve el avance semana a semana"],
            ["Resultados visibles en las primeras semanas", "Menos esfuerzo, más control", "Escalable cuando el negocio crezca"],
        ),
        "body": _by_tone(
            "La propuesta es directa: reunir la información en un solo lugar, automatizar lo repetitivo y revisar avances cada semana. Así se gana tiempo para decidir y se pierde menos en tareas que no aportan.",
            "La propuesta se apoya en tres movimientos: unificar la información, automatizar los procesos repetitivos y medir avances con indicadores compartidos. El resultado es una operación más rápida, trazable y fácil de dirigir.",
            "Lo que proponemos es sencillo de explicar: todo queda en un mismo sitio, lo repetitivo se automatiza y cada semana miramos juntos los avances. Sin grandes cambios ni curvas de aprendizaje largas.",
            "Esta es la vía más rápida para pasar de la intención al resultado: una plataforma única, procesos que se ejecutan solos y un cuadro de mando claro. Menos fricción, más control y resultados visibles desde las primeras semanas.",
        ),
        "callout": _by_tone("Una idea sencilla, bien ejecutada.", "Una propuesta clara, medible y escalable.", "Ordenar, automatizar y revisar: nada más.", "Menos fricción, más resultados."),
        "notes": _by_tone(
            "Explica la idea en una frase y compárala con el proceso actual. Pregunta si se entiende antes de seguir.",
            "Resume la propuesta en una frase de negocio: qué cambia, para quién y cuánto vale. Después pasa a los pilares.",
            "Cuenta cómo cambia un día normal de trabajo con la propuesta. Sin tecnicismos.",
            "Vende el resultado, no la herramienta: qué gana {audience} y en cuánto tiempo.",
        ),
    },
    "pilares": {
        "kind": "content",
        "titles": _by_tone("Tres piezas sencillas", "Tres palancas para el resultado", "Cómo funciona, paso a paso", "Tres palancas, un resultado"),
        "bullets": _by_tone(
            ["Ordenar la información", "Automatizar tareas repetitivas", "Revisar resultados cada semana"],
            ["Datos unificados para decidir rápido", "Procesos automatizados de extremo a extremo", "Seguimiento mensual con responsables claros"],
            ["Primero ordenamos la información", "Después automatizamos lo repetitivo", "Por último revisamos y ajustamos"],
            ["Datos claros para decidir hoy", "Automatización que ahorra horas", "Control semanal para no desviarse"],
        ),
        "body": _by_tone(
            "Primero ordenamos la información. Después automatizamos lo que se repite. Por último, revisamos los resultados cada semana para corregir a tiempo.",
            "Los datos se unifican en una única fuente de verdad; los procesos clave se automatizan de extremo a extremo; y un seguimiento mensual con responsables claros mantiene el rumbo.",
            "Empezamos ordenando la información para que todos miren los mismos números. Luego dejamos que el sistema haga lo repetitivo. Y cada semana revisamos los resultados para ajustar lo que haga falta.",
            "Tres palancas que se refuerzan entre sí: datos claros para decidir hoy, automatización que devuelve horas al equipo y un control semanal que evita desviaciones. Juntas multiplican el resultado.",
        ),
        "callout": _by_tone("Tres pasos, en este orden.", "Cada palanca tiene responsable e indicador.", "Ordenar, automatizar y revisar.", "Las tres juntas valen más que la suma."),
        "notes": _by_tone(
            "Un ejemplo breve por cada pieza. No te extiendas más de 30 segundos en cada una.",
            "Para cada palanca, indica qué se hace, quién lo lidera y cómo se mide. Evita entrar en detalles técnicos.",
            "Usa una secuencia sencilla: ordenar, automatizar y revisar. Pide confirmación al final de cada paso.",
            "Conecta cada palanca con un beneficio concreto y termina con la suma de los tres.",
        ),
    },
    "metricas": {
        "kind": "metrics",
        "titles": _by_tone("Lo que cambia con datos", "Impacto esperado en 12 meses", "Lo que se nota en el día a día", "Resultados que puedes exigir"),
        "bullets": _by_tone(
            ["Menos tiempo en tareas repetitivas", "Decisiones con datos actualizados"],
            ["Ahorro directo en horas administrativas", "Decisiones con datos en tiempo real"],
            ["Más tiempo para lo que importa", "Menos sorpresas al cerrar el mes"],
            ["Recupera horas cada semana", "Decisiones rápidas con datos fiables"],
        ),
        "metrics": _all(
            [
                {"value": "-40%", "label": "Tiempo en tareas manuales"},
                {"value": "+25%", "label": "Productividad del equipo"},
                {"value": "3 semanas", "label": "Para ver los primeros resultados"},
            ]
        ),
        "body": _by_tone(
            "Con tres indicadores basta para saber si funciona: tiempo ahorrado, productividad del equipo y velocidad para ver resultados.",
            "El impacto se mide con un cuadro de tres indicadores: reducción del tiempo dedicado a tareas manuales, mejora de la productividad y tiempo hasta el primer resultado visible.",
            "Para saber si va bien miramos tres cosas: cuánto tiempo nos devuelve, cuánto mejora el equipo y cuándo se nota. Nada más.",
            "Tres cifras para exigirnos resultados: menos tiempo en tareas repetitivas, más productividad y primeros frutos en tres semanas. Si no se mueven, corregimos.",
        ),
        "callout": _by_tone("Tres indicadores, una revisión al mes.", "Lo que no se mide no se gestiona: elige tres indicadores y revísalos cada mes.", "Con tres números claros basta para saber si funciona.", "Cifras concretas desde el primer mes."),
        "notes": _all("Presenta las cifras como metas a validar con {audience}, no como promesas. Explica cómo se calcula cada indicador y cada cuánto se revisará."),
    },
    "evidencia": {
        "kind": "table",
        "titles": _by_tone("Dónde se gana eficiencia", "Eficiencia medible en 90 días", "Los números hablan claro", "Datos que justifican decidir ya"),
        "bullets": _by_tone([], [], [], []),
        "table": {
            "headers": ["Indicador", "Situación actual", "Objetivo", "Mejora"],
            "rows": [
                ["Tiempo de cierre mensual", "10 días", "4 días", "-60%"],
                ["Errores en informes", "8 al mes", "1 al mes", "-87%"],
                ["Horas administrativas", "120 h/mes", "70 h/mes", "-42%"],
                ["Satisfacción interna", "6,5 / 10", "8,5 / 10", "+31%"],
            ],
        },
        "body": _by_tone(
            "La tabla compara la situación actual con el objetivo en cuatro indicadores. Las cifras son de ejemplo: cámbialas por los datos reales de tu equipo.",
            "La tabla resume cuatro indicadores de eficiencia, con la situación actual, el objetivo a 90 días y la mejora esperada. Sustituye los valores de ejemplo por los datos reales de la organización.",
            "Estos son los números que mejor enseñan el cambio: de dónde partimos, a dónde queremos llegar y cuánto mejora cada indicador. Ajústalos con tus propios datos.",
            "Cuatro indicadores demuestran el valor: menos tiempo de cierre, menos errores, menos horas administrativas y un equipo más satisfecho. Cada mejora es medible.",
        ),
        "callout": _by_tone("Cifras sencillas que cualquiera puede comprobar.", "Cada mejora tiene un indicador y un responsable.", "Números claros, decisiones más fáciles.", "Resultados que se pueden medir y exigir."),
        "notes": _all("Datos de ejemplo: sustitúyelos por los de tu negocio antes de presentar. Explica cómo se calculó cada valor y qué indicador vigilarás cada mes."),
    },
    "plan": {
        "kind": "table",
        "titles": _by_tone("Plan en tres pasos", "Plan de implantación en 8 semanas", "Qué pasa y cuándo", "De la decisión al resultado en 8 semanas"),
        "subtitle": _by_tone("Tres pasos, sin vueltas.", "Un camino corto desde la decisión hasta el resultado.", "Qué pasa, cuándo y quién se ocupa.", "Ocho semanas hasta el primer resultado medible."),
        "bullets": _by_tone([], [], [], []),
        "table": {
            "headers": ["Fase", "Qué se hace", "Plazo", "Responsable"],
            "rows": [
                ["1. Arranque", "Definir alcance y datos", "Semana 1-2", "Dirección"],
                ["2. Puesta en marcha", "Configurar y formar al equipo", "Semana 3-6", "Operaciones"],
                ["3. Revisión", "Medir resultados y ajustar", "Semana 7-8", "Responsable de área"],
            ],
        },
        "body": _by_tone(
            "El plan tiene tres fases: preparar, poner en marcha y revisar. En ocho semanas se puede tener el primer resultado medible.",
            "La implantación se organiza en tres fases de ocho semanas: arranque y definición, puesta en marcha con formación y revisión de resultados con ajustes. Cada fase tiene entregable y responsable.",
            "En las dos primeras semanas preparamos el terreno. Después configuramos y formamos al equipo. Al final revisamos los números y ajustamos lo que haga falta.",
            "Ocho semanas separan la decisión del primer resultado: dos de arranque, cuatro de puesta en marcha y dos de revisión. Sin parar la operación.",
        ),
        "callout": _by_tone("Tres fases, un responsable por fase.", "Plazos cortos, entregables claros y un responsable por fase.", "Cada fase termina con algo concreto entre manos.", "Primer resultado medible en la semana ocho."),
        "notes": _all("Concreta fechas y nombres para {audience}. Si el plazo es más largo, divide la puesta en marcha en entregas quincenales."),
    },
    "riesgos": {
        "kind": "content",
        "titles": _by_tone("Qué puede fallar y cómo evitarlo", "Riesgos bajo control desde el día uno", "Qué podría complicarse (y cómo lo evitamos)", "Sin sorpresas: riesgos ya cubiertos"),
        "bullets": _by_tone(
            ["Resistencia al cambio: formación práctica", "Datos incompletos: revisión semanal", "Falta de tiempo: entregas por fases"],
            ["Adopción del equipo: plan de formación", "Calidad del dato: validación semanal", "Desviaciones de plazo: comité quincenal"],
            ["Si cuesta arrancar, formamos al equipo", "Si faltan datos, los revisamos juntos", "Si hay retrasos, ajustamos prioridades"],
            ["Formación práctica para acelerar la adopción", "Revisiones semanales para cuidar el dato", "Entregas por fases para asegurar resultados"],
        ),
        "body": _by_tone(
            "Hay tres riesgos previsibles: resistencia al cambio, datos incompletos y falta de tiempo. Todos tienen una respuesta sencilla.",
            "Los riesgos principales son de adopción, calidad del dato y cumplimiento de plazos. Cada uno tiene una medida de control con responsable y frecuencia definidos.",
            "Lo normal es que aparezcan resistencias, datos incompletos o retrasos. La diferencia está en tener una respuesta preparada desde el principio.",
            "Ningún proyecto serio está libre de riesgos; la diferencia es llegar con las soluciones ya pensadas: formación práctica, validación semanal y entregas por fases.",
        ),
        "callout": _by_tone("Cada riesgo tiene una respuesta.", "Riesgos identificados, planes de respuesta listos.", "Anticipar evita sustos.", "Los riesgos ya tienen dueño y plan."),
        "notes": _all("Pregunta a {audience} qué le preocupa y responde con la medida de control correspondiente. No prometas riesgo cero."),
    },
    "inversion": {
        "kind": "table",
        "titles": _by_tone("Qué cuesta y qué devuelve", "Inversión y retorno esperado", "Cuánto cuesta y cuándo se recupera", "Inversión pequeña, retorno medible"),
        "bullets": _by_tone([], [], [], []),
        "table": {
            "headers": ["Concepto", "Importe", "Cuándo"],
            "rows": [
                ["Puesta en marcha", "4.500 €", "Semana 1"],
                ["Formación del equipo", "1.200 €", "Semana 3"],
                ["Soporte y mejora", "600 € / mes", "Desde el mes 2"],
                ["Retorno estimado", "+18.000 € / año", "Mes 6"],
            ],
        },
        "body": _by_tone(
            "La inversión inicial cubre la puesta en marcha y la formación. El retorno estimado llega en el mes seis. Ajusta las cifras a tu propuesta real.",
            "La inversión se reparte entre puesta en marcha, formación y soporte mensual. El retorno estimado a doce meses supera tres veces el coste inicial; las cifras son orientativas y deben validarse.",
            "La mayor parte del coste está al principio: poner en marcha y formar al equipo. Después queda un soporte mensual pequeño. El retorno se empieza a notar hacia el sexto mes.",
            "La inversión es acotada y el retorno se mide: por cada euro invertido se estiman tres de retorno en el primer año. Empieza pequeño y escala con datos.",
        ),
        "callout": _by_tone("Cifras de ejemplo: ajústalas antes de decidir.", "Inversión acotada, retorno medible a doce meses.", "Invierte poco al principio y amplía cuando funcione.", "Retorno estimado: tres euros por cada euro invertido."),
        "notes": _all("Sustituye los importes por los de tu propuesta real y explica en qué se basa el retorno estimado. Ten a mano el cálculo si preguntan."),
    },
    "decision": {
        "kind": "content",
        "titles": _by_tone("Qué necesitamos hoy", "Tres decisiones para arrancar", "Qué nos falta para empezar", "Tu decisión hoy, resultados en semanas"),
        "bullets": _by_tone(
            ["Aprobar el arranque esta semana", "Designar un responsable interno", "Reservar una hora semanal de revisión"],
            ["Aprobar alcance y presupuesto inicial", "Nombrar un responsable de proyecto", "Fijar revisión quincenal con dirección"],
            ["Un sí esta semana para arrancar", "Una persona de referencia en tu equipo", "Una reunión breve cada quince días"],
            ["Aprobar el arranque hoy mismo", "Nombrar un responsable interno", "Comenzar con un piloto medible"],
        ),
        "body": _by_tone(
            "Solo hacen falta tres decisiones: aprobar el arranque, designar un responsable y reservar una hora a la semana.",
            "Para arrancar se solicitan tres decisiones: aprobar alcance y presupuesto, nombrar un responsable de proyecto y fijar una revisión quincenal con dirección.",
            "Para empezar solo necesitamos tres cosas: tu sí, una persona de referencia y una reunión breve cada quince días.",
            "Tres decisiones y el proyecto está en marcha: aprobar hoy, nombrar un responsable y empezar con un piloto medible.",
        ),
        "callout": _by_tone("Tres decisiones y arrancamos.", "Decisión solicitada: luz verde para el piloto.", "Solo hace falta un sí y un nombre.", "Hoy se decide, esta semana se arranca."),
        "notes": _all("Pide cada decisión de forma explícita y anota quién se compromete a qué. Propón una fecha concreta para el arranque."),
    },
    "resumen": {
        "kind": "content",
        "titles": _by_tone("Recomendación en una frase", "Recomendación y decisión solicitada", "Lo que te propongo", "Un piloto de 30 días, sin riesgo"),
        "bullets": _by_tone(
            ["Empezar ya con un piloto pequeño", "Medir tres indicadores clave", "Decidir ampliar según resultados"],
            ["Pilotar en un área durante 30 días", "Evaluar ahorro y satisfacción del equipo", "Escalar si se cumplen los objetivos"],
            ["Probar con un equipo durante un mes", "Mirar juntos los resultados", "Ampliar si funciona"],
            ["Empieza con un equipo y un mes", "Mide ahorro, calidad y adopción", "Decide ampliar con datos"],
        ),
        "body": _by_tone(
            "La recomendación es empezar con un piloto pequeño, medir tres indicadores y ampliar solo si los resultados acompañan.",
            "Se recomienda un piloto de 30 días en un área, con tres indicadores de evaluación y una decisión de escalado basada en resultados.",
            "Te propongo probar con un equipo durante un mes, mirar juntos los resultados y ampliar solo si funciona.",
            "Un piloto de 30 días elimina el riesgo: inversión mínima, resultados medibles y una decisión de ampliación basada en datos.",
        ),
        "callout": _by_tone("Empezar pequeño, medir y ampliar.", "Piloto de 30 días: decide con datos, no con intuiciones.", "Probar, medir y decidir sin comprometerlo todo.", "Riesgo mínimo, aprendizaje máximo en 30 días."),
        "notes": _all("Termina repitiendo la recomendación en una frase y la decisión que pides. Deja claro qué pasa la semana siguiente si hay luz verde."),
    },
}

_POOL_PRESENTATION = ["retos", "propuesta", "pilares", "metricas", "evidencia", "plan", "riesgos", "inversion", "decision", "resumen"]
_POOL_REPORT = ["retos", "propuesta", "pilares", "evidencia", "metricas", "plan", "riesgos", "inversion", "resumen", "decision"]

_CONTEXT_TITLES = _by_tone("De dónde partimos", "Punto de partida", "Lo que nos cuentas", "La situación actual en datos")
_CONTEXT_CALLOUTS = _by_tone(
    "Lo importante: partir de datos reales, no de suposiciones.",
    "Este punto de partida guía las decisiones de la propuesta.",
    "Esto es lo que hay; a partir de aquí construimos.",
    "Con estos datos, la oportunidad es concreta.",
)


def _section_from_blueprint(key: str, brief: Brief) -> Section:
    bp = _BLUEPRINTS[key]
    tone = brief.tone
    section = Section(
        kind=bp["kind"],
        title=bp["titles"][tone],
        subtitle=bp.get("subtitle", {}).get(tone, ""),
        bullets=list(bp["bullets"][tone]),
        body=_fmt(bp["body"][tone], brief),
        callout=_fmt(bp["callout"][tone], brief),
        notes=_fmt(bp["notes"][tone], brief),
    )
    if "table" in bp:
        section.table = TableData(
            headers=list(bp["table"]["headers"]),
            rows=[list(r) for r in bp["table"]["rows"]],
            caption="",
        ).normalized()
    if "metrics" in bp:
        section.metrics = [dict(m) for m in bp["metrics"][tone]]
    return section.normalized()


def _cover_section(brief: Brief, title: str) -> Section:
    return Section(
        kind="cover",
        title=title,
        subtitle=_cover_subtitle(brief.tone),
        notes=_fmt("Abre con una frase que resuma el objetivo: {objective}. Preséntate y di cuánto durará la conversación.", brief),
    ).normalized()


def _closing_section(brief: Brief) -> Section:
    titles = {
        "simple": "Siguientes pasos",
        "ejecutivo": "Próximos pasos",
        "natural": "Qué hacemos ahora",
        "persuasivo": "Empecemos esta semana",
    }
    subtitles = {
        "simple": "Tres pasos y empezamos.",
        "ejecutivo": "De la propuesta a la acción en tres decisiones.",
        "natural": "Hablamos, arrancamos y te enseño avances.",
        "persuasivo": "Un sí esta semana y primer resultado en 21 días.",
    }
    bullets = {
        "simple": ["Confirmar el alcance", "Empezar la semana que viene", "Revisar avances cada viernes"],
        "ejecutivo": ["Validar propuesta y presupuesto", "Firmar inicio y planificar el arranque", "Primera revisión de resultados en 30 días"],
        "natural": ["Hablamos esta semana", "Arrancamos en cuanto lo confirmes", "Te enseño avances cada viernes"],
        "persuasivo": ["Confirma el arranque hoy", "Primer resultado en 21 días", "Revisión conjunta cada viernes"],
    }
    tone = brief.tone
    return Section(
        kind="closing",
        title=titles[tone],
        subtitle=subtitles[tone],
        bullets=list(bullets[tone]),
        body=_fmt("El siguiente paso es sencillo: confirmar el arranque y fijar la primera revisión.", brief),
        callout="",
        notes=_fmt("Cierra con una pregunta concreta y propone fecha para el siguiente paso. Recuerda el objetivo: {objective}.", brief),
    ).normalized()


def _context_section(brief: Brief, for_presentation: bool) -> Section:
    tone = brief.tone
    context = brief.context.strip()
    if for_presentation:
        sentences = _split_sentences(context)
        bullets = [s[:240] for s in sentences[:3]]
        notes = "Contexto completo aportado:\n" + context[:1800]
        return Section(
            kind="content",
            title=_CONTEXT_TITLES[tone],
            subtitle="Datos y notas que has compartido.",
            bullets=bullets,
            notes=notes,
        ).normalized()
    paragraphs = [p.strip() for p in re.split(r"\n\s*\n|\n", context) if p.strip()]
    body = "\n\n".join(paragraphs)[:1400]
    return Section(
        kind="content",
        title=_CONTEXT_TITLES[tone],
        subtitle="Datos y notas que has compartido.",
        body=body,
        callout=_CONTEXT_CALLOUTS[tone],
        notes="",
    ).normalized()


# ---------------------------------------------------------------------------
# Hojas de Excel de ejemplo (modo manual)
# ---------------------------------------------------------------------------


# ---------------------------------------------------------------------------
# Hojas de Excel de ejemplo (modo manual)
# ---------------------------------------------------------------------------


def build_default_sheets(topic: str = "", tone: str = "ejecutivo", context: str = "") -> list[SheetModel]:
    """Modelo financiero de 2 hojas con fórmulas reales y gráficos nativos."""
    topic_clean = (topic or "el proyecto").strip()
    months = _next_months(6)
    units = [120, 132, 145, 160, 176, 194]
    price = "49"
    costs = [4200, 4380, 4570, 4790, 5020, 5260]

    model_rows: list[list[str]] = []
    for i, month in enumerate(months):
        row_number = i + 2  # fila 1 = encabezados
        model_rows.append(
            [
                month,
                str(units[i]),
                price,
                f"=B{row_number}*C{row_number}",
                str(costs[i]),
                f"=D{row_number}-E{row_number}",
                f"=IFERROR(F{row_number}/D{row_number},0)",
            ]
        )
    model_rows.append(["TOTAL", "=SUM(B2:B7)", "", "=SUM(D2:D7)", "=SUM(E2:E7)", "=SUM(F2:F7)", ""])
    model_rows.append(["PROMEDIO", "=AVERAGE(B2:B7)", "", "=AVERAGE(D2:D7)", "=AVERAGE(E2:E7)", "=AVERAGE(F2:F7)", "=AVERAGE(G2:G7)"])

    model_headers = ["Mes", "Unidades", "Precio unitario", "Ingresos", "Costes", "Margen bruto", "Margen %"]
    subtitle = "Proyección a 6 meses. Cambia unidades, precio o costes: las fórmulas se recalculan solas."
    if context.strip():
        subtitle += " Basado en el contexto aportado."
    model_sheet = SheetModel(
        name="Modelo",
        title=f"Modelo financiero · {topic_clean}",
        subtitle=subtitle,
        headers=model_headers,
        rows=model_rows,
        column_formats={
            "Mes": "text",
            "Unidades": "integer",
            "Precio unitario": "currency",
            "Ingresos": "currency",
            "Costes": "currency",
            "Margen bruto": "currency",
            "Margen %": "percent",
        },
        total_rows=[6, 7],
        chart=ChartSpec(
            chart_type="bar",
            title="Ingresos y costes por mes",
            category_col=0,
            series_cols=[3, 4],
        ),
    )

    scenario_headers = ["Escenario", "Unidades mes 1", "Crecimiento mensual", "Precio", "Ingresos mes 6", "Ingresos 6 meses"]
    scenario_rows = [
        ["Conservador", "100", "0.05", price, "=B2*(1+C2)^5*D2", "=B2*D2*((1+C2)^6-1)/C2"],
        ["Base", "120", "0.1", price, "=B3*(1+C3)^5*D3", "=B3*D3*((1+C3)^6-1)/C3"],
        ["Optimista", "140", "0.15", price, "=B4*(1+C4)^5*D4", "=B4*D4*((1+C4)^6-1)/C4"],
        ["MEJOR ESCENARIO", "", "", "", "", "=MAX(F2:F4)"],
    ]
    scenario_sheet = SheetModel(
        name="Escenarios",
        title=f"Escenarios · {topic_clean}",
        subtitle="Tres hipótesis de crecimiento. Edita unidades, crecimiento y precio: el resto se calcula.",
        headers=scenario_headers,
        rows=scenario_rows,
        column_formats={
            "Escenario": "text",
            "Unidades mes 1": "integer",
            "Crecimiento mensual": "percent",
            "Precio": "currency",
            "Ingresos mes 6": "currency",
            "Ingresos 6 meses": "currency",
        },
        total_rows=[3],
        chart=ChartSpec(
            chart_type="bar",
            title="Ingresos a 6 meses por escenario",
            category_col=0,
            series_cols=[5],
        ),
    )
    return [model_sheet.normalized(used_names=[]), scenario_sheet.normalized(used_names=["Modelo"])]


def blank_sheet(name: str = "Hoja 1", used_names: list[str] | None = None) -> SheetModel:
    return SheetModel(
        name=name,
        title="",
        subtitle="",
        headers=["Concepto", "Cantidad", "Importe"],
        rows=[["", "", ""], ["", "", ""], ["", "", ""]],
        column_formats={"Concepto": "text", "Cantidad": "integer", "Importe": "currency"},
        total_rows=[],
        chart=None,
    ).normalized(used_names=used_names or [])


# ---------------------------------------------------------------------------
# Documento manual
# ---------------------------------------------------------------------------


# ---------------------------------------------------------------------------
# Documento manual
# ---------------------------------------------------------------------------


def _manual_document(brief: Brief) -> DocumentModel:
    tone = brief.tone
    focus = brief.focus
    title = _capitalize(brief.title) if brief.title else _capitalize(_default_title(brief))
    doc = DocumentModel(
        title=title,
        subtitle=_cover_subtitle(tone),
        author=brief.author,
        company=brief.company,
        date=_today_es(),
        client=brief.client,
        tone=tone,
        palette=brief.palette,
        focus=focus,
        provider="manual",
        template_path=brief.template_path,
        template_kind=brief.template_kind or template_kind_from_path(brief.template_path),
    )

    if focus == "spreadsheet":
        doc.sections = []
        doc.sheets = build_default_sheets(brief.topic, tone, brief.context)
        return doc.normalized()

    if focus == "presentation":
        total = max(3, min(12, brief.num_sections))
        content_slots = max(1, total - 2)
        content: list[Section] = []
        if brief.context:
            content.append(_context_section(brief, for_presentation=True))
        for key in _POOL_PRESENTATION[: max(0, content_slots - len(content))]:
            content.append(_section_from_blueprint(key, brief))
        doc.sections = [_cover_section(brief, title), *content, _closing_section(brief)]
        doc.sheets = []
        return doc.normalized()

    # report o pack
    total = max(3, min(10, brief.num_sections))
    sections: list[Section] = []
    if brief.context:
        sections.append(_context_section(brief, for_presentation=False))
    for key in _POOL_REPORT[: max(0, total - len(sections))]:
        sections.append(_section_from_blueprint(key, brief))
    doc.sections = sections
    doc.sheets = build_default_sheets(brief.topic, tone, brief.context) if focus == "pack" else []
    return doc.normalized()


def create_blank_document(brief: Brief) -> DocumentModel:
    """Documento vacío con la estructura mínima para empezar a escribir a mano."""
    brief = brief.normalized()
    title = _capitalize(brief.title) if brief.title else (_capitalize(brief.topic) if brief.topic else "Documento sin título")
    doc = DocumentModel(
        title=title,
        subtitle=_cover_subtitle(brief.tone) if brief.focus == "presentation" else "",
        author=brief.author,
        company=brief.company,
        date=_today_es(),
        client=brief.client,
        tone=brief.tone,
        palette=brief.palette,
        focus=brief.focus,
        provider="manual",
        template_path=brief.template_path,
        template_kind=brief.template_kind or template_kind_from_path(brief.template_path),
    )
    if brief.focus == "spreadsheet":
        doc.sections = []
        doc.sheets = [blank_sheet("Hoja 1")]
    elif brief.focus == "presentation":
        doc.sections = [
            _cover_section(brief, title),
            Section(kind="content", title="Nueva diapositiva", notes="Escribe aquí lo que dirás en voz alta."),
        ]
    else:
        doc.sections = [
            Section(
                kind="content",
                title="Nueva sección",
                body="Escribe aquí el contenido de la sección.",
                callout="Idea clave de la sección.",
            )
        ]
        if brief.focus == "pack":
            doc.sheets = [blank_sheet("Hoja 1")]
    return doc.normalized()


# ---------------------------------------------------------------------------
# IA externa: Gemini / OpenAI / Groq
# ---------------------------------------------------------------------------


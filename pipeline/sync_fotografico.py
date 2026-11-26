# -*- coding: utf-8 -*-
"""
Sincroniza dim_lf_general_fotografico_antes_despues (Athena) -- Davor,
2026-10-30: "vamos a cruzar con otras 2 tablas del ETL... considerar PDVs
con ejecución: relevos que el mercaderista relevó tanto foto". Mismo patrón
que traer_visitas_historico.py (Athena -> Postgres directo, sin Excel
intermedio).

"Comenzemos cruzando solo el mes de Octubre 2026 hacia adelante" -- el
histórico desde el 2026-09-30 (arranque) se sincronizó UNA vez a mano
completo; de ahí en adelante, mismo criterio que ya corrigió este problema
para Visitas (traer_visitas_historico.py): ventana móvil de los últimos
VENTANA_DIAS días en cada corrida automática, no todo el período completo
cada vez -- este paso corre cada 5 min dentro de pipeline_completo.py, y
re-traer un período que solo crece desde Athena en cada corrida es el mismo
error que ya rompió el pipeline antes.

Uso: python sync_fotografico.py [YYYY-MM-DD]
     (sin argumento, usa la ventana móvil de VENTANA_DIAS días)
"""
import datetime as dt
import os
import sys

import pandas as pd
from sqlalchemy.dialects.postgresql import insert as pg_insert

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from dimension_models import EjecucionFotografica, get_engine  # noqa: E402

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from athena_client import traer_fotografico  # noqa: E402

FECHA_INICIO_SISTEMA = "2026-09-30"
VENTANA_DIAS = int(os.environ.get("VENTANA_DIAS_FOTOGRAFICO", "15"))
TAMANO_LOTE = 2000


def _desde_por_defecto():
    ventana = (dt.date.today() - dt.timedelta(days=VENTANA_DIAS)).isoformat()
    return max(FECHA_INICIO_SISTEMA, ventana)


def _categoria(etiqueta):
    if "Femenino" in etiqueta:
        return "FEMENINO"
    if "Adulto" in etiqueta:
        return "ADULTO"
    return None


def _lado(etiqueta):
    # "Despues"/"Después" -- ver nota de acentos en athena_client.py.
    if etiqueta.startswith("Antes"):
        return "ANTES"
    if etiqueta.startswith("Despues") or etiqueta.startswith("Después"):
        return "DESPUES"
    return None


def _es_tipo_ejecucion(etiqueta):
    return etiqueta.strip().upper().startswith("TIPO EJECUCI")


# Campaña 987 (Davor, 2026-11-26): "con ejecución" para esa campaña deja de
# depender de las fotos Antes/Después -- pasa a depender ÚNICAMENTE de la
# respuesta de "TIPO EJECUCIÓN" de la visita (1 sola respuesta por visita,
# no por categoría -- "por mientras dejemos solo el general", sin separar
# Nosotras/TENA con este criterio todavía). Las campañas 924 y 998 (y
# cualquier otra) NO cambian -- siguen con el criterio de siempre (foto
# Antes Y Después, ver pivotar()).
CAMPANAS_CRITERIO_TIPO_EJECUCION = {987}
VALORES_TIPO_EJECUCION_CON_EJECUCION = {"CAMBIO POP", "SE CAMBIO/REPUSO VENTANA", "EMBOLSADO"}


def _tiene_ejecucion_valida(valor):
    """True si ALGUNA de las opciones elegidas en "TIPO EJECUCIÓN" (el campo
    es multiselección, Athena las junta separadas por "|") está en
    VALORES_TIPO_EJECUCION_CON_EJECUCION -- Davor, 2026-11-26, hallazgo
    real: comparar el texto completo dejaba afuera cualquier combinación
    que SÍ incluía una opción válida."""
    if pd.isna(valor):
        return False
    opciones = {o.strip().upper() for o in str(valor).split("|")}
    return bool(opciones & VALORES_TIPO_EJECUCION_CON_EJECUCION)


def _es_fachada_despues(etiqueta):
    # Davor, 2026-10-30: "sería las que trae FOTO DESPUES FACHADA" -- a
    # diferencia de Cuidado Femenino/Adulto, NO hay variante "Antes" en
    # alcance (no se pidió) ni variantes numeradas reales dentro de nuestro
    # actividad_id/fecha (confirmado contra Athena). Es por-VISITA, no
    # por-categoría (una sola foto de fachada cubre toda la visita).
    e = etiqueta.strip().upper()
    return e.startswith("FOTO DESPUES FACHADA") or e.startswith("FOTO DESPUÉS FACHADA")


def pivotar(df):
    """Devuelve una fila por (visita_id, categoria) con con_ejecucion
    resuelto -- True si hay foto Antes Y foto Despues (cualquier variante
    numerada de Despues cuenta, ambas con valor no vacío), SALVO para la
    campaña 987 (ver CAMPANAS_CRITERIO_TIPO_EJECUCION): ahí con_ejecucion
    se resuelve por la respuesta de "TIPO EJECUCIÓN" de la visita en vez de
    por fotos (Davor, 2026-11-26) -- "Tipo Ejecución" es 1 sola respuesta
    por visita (no por categoría), así que se aplica igual a TODAS las
    categorías de esa visita_id. Además de con_ejecucion, trae las URLs de
    las fotos (Davor, 2026-10-30: "link para ver la foto del antes, despues
    y fachada de la última ejecución") -- cualquiera de las variantes si
    hay más de una por lado, no se pidió distinguir cuál."""
    if not len(df):
        return pd.DataFrame(columns=[
            "visita_id", "punto_venta_id", "fecha", "categoria", "con_ejecucion",
            "dni_usuario", "nombre_usuario", "actividad_id",
            "foto_antes_url", "foto_despues_url", "foto_fachada_url",
        ])

    df = df.copy()
    df["tiene_valor"] = df["componente_valor"].notna() & (df["componente_valor"].astype(str).str.strip() != "")
    df = df[df["tiene_valor"]]

    es_fachada = df["componente_etiqueta"].apply(_es_fachada_despues)
    fachada_por_visita = (
        df[es_fachada].drop_duplicates(subset=["visita_id"]).set_index("visita_id")["componente_valor"]
    )

    # "TIPO EJECUCIÓN" (Davor, 2026-11-26) -- se extrae ACÁ, antes del
    # dropna(["categoria","lado"]) de más abajo que la descartaría igual
    # (_categoria()/_lado() devuelven None para esta etiqueta, no es
    # Antes/Despues de ninguna categoría). campana_por_visita: de qué
    # campaña es cada visita_id (viene en TODAS las filas, no solo en la de
    # "Tipo Ejecución" -- drop_duplicates sobre el df completo para no
    # depender de que esa etiqueta puntual haya llegado).
    es_tipo_ejecucion = df["componente_etiqueta"].apply(_es_tipo_ejecucion)
    filas_tipo_ejecucion = df[es_tipo_ejecucion].drop_duplicates(subset=["visita_id"])
    tipo_ejecucion_por_visita = filas_tipo_ejecucion.set_index("visita_id")["componente_valor"]
    # Contexto (PDV/fecha/usuario) de la fila de "TIPO EJECUCIÓN" misma --
    # hace falta aparte del "contexto" de más abajo (armado solo a partir de
    # las etiquetas Antes/Despues Cuidado Femenino/Adulto) porque, para la
    # campaña 987, una visita puede responder "TIPO EJECUCIÓN" SIN tener
    # ninguna foto Antes/Despues de Cuidado Femenino/Adulto (hallazgo real,
    # Davor 2026-11-26: en el Excel de esa campaña categoria1/categoria2
    # vienen como "GENERAL", no "Cuidado Femenino"/"Cuidado del Adulto") --
    # sin esto esa visita nunca generaba NINGUNA fila (categoria/lado salían
    # None, dropna la descartaba) y "con ejecución" se perdía entera, no
    # solo el criterio: ver bloque "visitas sin categoria" más abajo.
    contexto_tipo_ejecucion = filas_tipo_ejecucion.set_index("visita_id")[
        ["punto_venta_id", "fecha", "dni_usuario", "nombre_usuario", "actividad_id"]
    ]
    campana_por_visita = (
        df.drop_duplicates(subset=["visita_id"]).set_index("visita_id")["campana_id"]
        if "campana_id" in df.columns else pd.Series(dtype=object)
    )

    df = df[~es_fachada & ~es_tipo_ejecucion].copy()
    df["categoria"] = df["componente_etiqueta"].apply(_categoria)
    df["lado"] = df["componente_etiqueta"].apply(_lado)
    df = df.dropna(subset=["categoria", "lado"])

    presentes = (
        df.groupby(["visita_id", "categoria", "lado"]).size().unstack(fill_value=0)
    )
    con_ejecucion = (presentes.get("ANTES", 0) > 0) & (presentes.get("DESPUES", 0) > 0)

    url_por_lado = (
        df.drop_duplicates(subset=["visita_id", "categoria", "lado"])
        .set_index(["visita_id", "categoria", "lado"])["componente_valor"]
    )

    contexto = (
        df.drop_duplicates(subset=["visita_id", "categoria"])
        .set_index(["visita_id", "categoria"])[["punto_venta_id", "fecha", "dni_usuario", "nombre_usuario", "actividad_id"]]
    )
    resultado = contexto.join(con_ejecucion.rename("con_ejecucion")).reset_index()

    # Override por campaña 987 -- reemplaza con_ejecucion (el de fotos) por
    # el de "TIPO EJECUCIÓN" para TODAS las filas (cualquier categoría) de
    # una visita_id de esa campaña. Visita sin respuesta de Tipo Ejecución
    # (NaN) -- con_ejecucion=False, no se asume nada.
    #
    # Davor, 2026-11-26 (hallazgo real contra datos de producción): el
    # campo es MULTISELECCIÓN -- Athena trae varias opciones juntas
    # separadas por " | " (ej. "SE CAMBIO/REPUSO VENTANA | EMBOLSADO", o
    # "SE MANTIENE EXHIBICIÓN | CAMBIO POP | SE CAMBIO/REPUSO VENTANA"), no
    # siempre un solo valor exacto. Comparar el texto COMPLETO contra el set
    # de valores válidos (como se hacía antes) dejaba afuera cualquier
    # combinación que SÍ incluía una opción válida -- "Con ejecución
    # (General)" bajaba de más (3567 -> 3150 en una corrida real) porque
    # cientos de filas con ejecución real quedaban marcadas False solo por
    # venir acompañadas de otra opción en la misma respuesta. Ahora se
    # separa por "|" y basta con que CUALQUIERA de las opciones elegidas
    # esté en VALORES_TIPO_EJECUCION_CON_EJECUCION.
    campana_de_fila = resultado["visita_id"].map(campana_por_visita)
    campana_de_fila_num = pd.to_numeric(campana_de_fila, errors="coerce")
    usa_tipo_ejecucion = campana_de_fila_num.isin(CAMPANAS_CRITERIO_TIPO_EJECUCION)
    if usa_tipo_ejecucion.any():
        tipo_ejecucion_de_fila = resultado["visita_id"].map(tipo_ejecucion_por_visita)
        con_ejecucion_por_tipo = tipo_ejecucion_de_fila.apply(_tiene_ejecucion_valida)
        resultado.loc[usa_tipo_ejecucion, "con_ejecucion"] = con_ejecucion_por_tipo[usa_tipo_ejecucion]

    # Visitas de campaña 987 con "TIPO EJECUCIÓN" respondido pero SIN
    # ninguna fila Antes/Despues de categoría (ver comentario de
    # contexto_tipo_ejecucion más arriba) -- hallazgo real: Giovanna tenía
    # 203 relevos reales en la app de campo (columna RELEVO = "SI SE HIZO
    # EJECUCIÓN") pero solo ~70 llegaban a `resultado`, porque la enorme
    # mayoría de sus visitas nunca generan fila Cuidado Femenino/Adulto.
    # Se agregan acá como categoria "GENERAL" (mismo nombre que usa el
    # Excel de esa campaña para categoria1/categoria2) -- sin URLs de foto
    # (esa visita no tiene Antes/Despues de ninguna categoría conocida, así
    # que no hay nada que enlazar).
    if "campana_id" in df.columns and len(contexto_tipo_ejecucion):
        campana_por_visita_num = pd.to_numeric(campana_por_visita, errors="coerce")
        visitas_987_con_tipo = [
            vid for vid in tipo_ejecucion_por_visita.index
            if campana_por_visita_num.get(vid) in CAMPANAS_CRITERIO_TIPO_EJECUCION
        ]
        visitas_ya_en_resultado = set(resultado["visita_id"]) if len(resultado) else set()
        faltantes = [vid for vid in visitas_987_con_tipo if vid not in visitas_ya_en_resultado]
        if faltantes:
            filas_nuevas = contexto_tipo_ejecucion.loc[faltantes].reset_index()
            filas_nuevas["categoria"] = "GENERAL"
            filas_nuevas["con_ejecucion"] = [
                _tiene_ejecucion_valida(tipo_ejecucion_por_visita.get(vid)) for vid in faltantes
            ]
            resultado = pd.concat([resultado, filas_nuevas], ignore_index=True)

    resultado["foto_antes_url"] = resultado.apply(
        lambda f: url_por_lado.get((f["visita_id"], f["categoria"], "ANTES")), axis=1
    )
    resultado["foto_despues_url"] = resultado.apply(
        lambda f: url_por_lado.get((f["visita_id"], f["categoria"], "DESPUES")), axis=1
    )
    resultado["foto_fachada_url"] = resultado["visita_id"].map(fachada_por_visita)
    return resultado


def preparar_filas(resultado):
    r = resultado.copy()
    r["visita_id"] = r["visita_id"].astype(str).str.replace(r"\.0$", "", regex=True)
    r["punto_venta_id"] = r["punto_venta_id"].astype(str)
    r["fecha"] = pd.to_datetime(r["fecha"], format="%Y-%m-%d", errors="coerce").dt.date
    r["dni_usuario"] = r["dni_usuario"].astype(str).str.zfill(8)
    r["actividad_id"] = pd.to_numeric(r["actividad_id"], errors="coerce").astype("Int64")
    # .astype(object).where(...) en vez de simplemente dejar el faltante como
    # está (Davor, 2026-10-30, bug real encontrado en el backfill en vivo):
    # pandas 3.x infiere dtype "str" para estas 3 columnas (vienen de
    # url_por_lado.get(), que sí devuelve None de verdad) y bajo ese dtype
    # un faltante se representa como float('nan'), NO como None -- ese nan
    # sobrevivía hasta el INSERT a Postgres y psycopg2 lo guardaba como el
    # string literal "NaN" en la columna TEXT en vez de NULL real. Pasar la
    # columna a dtype "object" antes del .where() rompe esa inferencia y
    # preserva None de verdad.
    for col in ("foto_antes_url", "foto_despues_url", "foto_fachada_url"):
        r[col] = r[col].astype(object).where(r[col].notna(), None)
    r = r.dropna(subset=["visita_id", "punto_venta_id", "fecha", "categoria"])
    return r[[
        "visita_id", "punto_venta_id", "fecha", "categoria", "con_ejecucion",
        "dni_usuario", "nombre_usuario", "actividad_id",
        "foto_antes_url", "foto_despues_url", "foto_fachada_url",
    ]].to_dict("records")


def upsert_ejecucion(filas):
    if not filas:
        return 0
    engine = get_engine()
    procesadas = 0
    with engine.begin() as conn:
        for i in range(0, len(filas), TAMANO_LOTE):
            lote = filas[i:i + TAMANO_LOTE]
            stmt = pg_insert(EjecucionFotografica.__table__).values(lote)
            stmt = stmt.on_conflict_do_update(
                constraint="uq_ejecucion_fotografica_visita_categoria",
                set_={
                    "con_ejecucion": stmt.excluded.con_ejecucion,
                    "punto_venta_id": stmt.excluded.punto_venta_id,
                    "fecha": stmt.excluded.fecha,
                    "dni_usuario": stmt.excluded.dni_usuario,
                    "nombre_usuario": stmt.excluded.nombre_usuario,
                    "actividad_id": stmt.excluded.actividad_id,
                    "foto_antes_url": stmt.excluded.foto_antes_url,
                    "foto_despues_url": stmt.excluded.foto_despues_url,
                    "foto_fachada_url": stmt.excluded.foto_fachada_url,
                },
            )
            conn.execute(stmt)
            procesadas += len(lote)
    return procesadas


def main():
    desde = sys.argv[1] if len(sys.argv) > 1 else _desde_por_defecto()
    desde = dt.date.fromisoformat(desde).isoformat()  # valida formato antes de concatenar en SQL
    df = traer_fotografico(desde)
    resultado = pivotar(df)
    print(f"Pares visita+categoría resueltos: {len(resultado)} ({int(resultado['con_ejecucion'].sum())} con ejecución)")
    filas = preparar_filas(resultado)
    procesadas = upsert_ejecucion(filas)
    print(f"Sincronizadas (upsert) a Postgres: {procesadas} filas.")


if __name__ == "__main__":
    main()

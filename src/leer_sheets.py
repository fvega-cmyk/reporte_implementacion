"""
Lee la hoja Actividades, filtra implementaciones y agrupa por campaña.

Dos modos de filtro:

  1) UN SOLO DÍA (actualizador y notificador interno):
         cargar_datos(hoy)
     Incluye filas cuyo período [FECHA_INICIO, FECHA_TERMINO] contiene a hoy.

  2) RANGO DE FECHAS (notificador externo, martes → lunes):
         cargar_datos(desde=martes, hasta=lunes)
     Incluye toda fila cuyo período se SOLAPE con la ventana, no solo las que
     empiezan dentro de ella. Así una campaña que corrió de miércoles a viernes
     entra igual, y una que empieza justo hoy lunes también.

Además: se pueden excluir las campañas cuyo PROCESO está 100% en "Cancelado"
(se usa en ambos notificadores; el actualizador las sigue generando en Drive).
"""
from datetime import date
from collections import defaultdict

from google_clients import get_gspread
from config import (
    SHEET_ID, HOJA_DATOS, IDX,
    PROCESOS_CANCELADO, CANCELADAS_IGNORAR_VACIOS,
    DIAS_GRACIA_PENDIENTES, PROCESOS_PENDIENTES,
)
from datetime import timedelta
from utils import normalizar, parse_fecha
from columnas import sincronizar_idx


def leer_actividades():
    """Devuelve (headers, filas) leyendo toda la hoja."""
    gc = get_gspread()
    sh = gc.open_by_key(SHEET_ID)
    ws = sh.worksheet(HOJA_DATOS)
    datos = ws.get_all_values()  # lista de listas (strings)
    if not datos:
        return [], []
    headers = datos[0]
    filas = datos[1:]

    # Acá se resuelve el IDX contra los encabezados REALES de la planilla.
    # Todo lo que viene después (filtros, generadores, correos) usa el
    # resultado de esta llamada. Si falta una columna obligatoria, corta acá
    # con un error claro en vez de devolver cero filas más abajo.
    sincronizar_idx(headers)

    return headers, filas


def _ancho_minimo():
    """
    Ancho al que hay que rellenar cada fila.

    Se calcula en cada llamada y no al importar el módulo, porque IDX recién
    existe después de leer la planilla. El +1 deja lugar a la columna virtual
    vacía donde apuntan los campos opcionales que la planilla no tiene.
    """
    import config
    if config.ANCHO_FILA:
        return config.ANCHO_FILA
    return (max(IDX.values()) + 1) if IDX else 0


def _rellenar(row):
    """Padding por si la fila viene corta o por la columna virtual vacía."""
    ancho = _ancho_minimo()
    if len(row) < ancho:
        return row + [""] * (ancho - len(row))
    return row


# ============================================================
# FILTRO POR FECHAS
# ============================================================
def filtrar_activas(filas, desde, hasta=None):
    """
    Filtra filas con ACTIVIDAD='implementacion' cuyo período de fechas se
    SOLAPA con la ventana [desde, hasta].

    Si `hasta` es None, se asume hasta = desde (comportamiento de un solo día,
    idéntico al original: ini <= hoy <= ter).
    """
    if hasta is None:
        hasta = desde

    activas = []
    for row in filas:
        row = _rellenar(row)

        if normalizar(row[IDX["ACTIVIDAD"]]) != "implementacion":
            continue

        ini = parse_fecha(row[IDX["FECHA_INICIO"]])
        ter = parse_fecha(row[IDX["FECHA_TERMINO"]])
        if not ini or not ter:
            continue

        # Solape de intervalos: [ini, ter] ∩ [desde, hasta] != vacío
        if ini <= hasta and ter >= desde:
            activas.append(row)

    return activas


def terminadas_con_pendientes(filas, hoy, dias_gracia=DIAS_GRACIA_PENDIENTES):
    """
    Campañas de implementación que YA terminaron (FECHA DE TERMINO < hoy),
    hace como máximo `dias_gracia` días, y que todavía tienen al menos una
    sala pendiente (PROCESO en PROCESOS_PENDIENTES).

    Devuelve (filas, resumen):
      - filas: TODAS las filas de esas campañas (no solo las pendientes),
        para que el reporte muestre la campaña completa.
      - resumen: {campaña: (fecha_termino, n_pendientes)} para el log.
    """
    if not dias_gracia or dias_gracia <= 0:
        return [], {}

    limite = hoy - timedelta(days=dias_gracia)
    por_campana = defaultdict(list)
    for row in filas:
        row = _rellenar(row)
        if normalizar(row[IDX["ACTIVIDAD"]]) != "implementacion":
            continue
        ter = parse_fecha(row[IDX["FECHA_TERMINO"]])
        if not ter or not (limite <= ter < hoy):
            continue
        campana = (row[IDX["CAMPANA"]] or "SIN CAMPAÑA").strip()
        por_campana[campana].append((row, ter))

    filas_out, resumen = [], {}
    for campana, items in por_campana.items():
        pendientes = sum(
            1 for row, _ in items
            if normalizar(row[IDX["PROCESO"]]) in PROCESOS_PENDIENTES
        )
        if pendientes:
            filas_out.extend(row for row, _ in items)
            resumen[campana] = (max(t for _, t in items), pendientes)
    return filas_out, resumen


# ============================================================
# AGRUPACIÓN
# ============================================================
def agrupar_por_campana(activas):
    """Agrupa filas por nombre de campaña."""
    grupos = defaultdict(list)
    for row in activas:
        campana = (row[IDX["CAMPANA"]] or "SIN CAMPAÑA").strip()
        grupos[campana].append(row)
    return dict(grupos)


# ============================================================
# CAMPAÑAS 100% CANCELADAS
# ============================================================
def estado_cancelacion(filas):
    """
    Analiza la columna PROCESO de una campaña.
    Devuelve (esta_100_cancelada, cancelados, considerados, vacios).
    """
    cancelados = 0
    considerados = 0
    vacios = 0

    for row in filas:
        proc = normalizar(row[IDX["PROCESO"]])
        if not proc:
            vacios += 1
            if CANCELADAS_IGNORAR_VACIOS:
                continue          # no cuenta ni a favor ni en contra
            considerados += 1     # cuenta como "no cancelada"
            continue
        considerados += 1
        if proc in PROCESOS_CANCELADO:
            cancelados += 1

    cancelada = considerados > 0 and cancelados == considerados
    return cancelada, cancelados, considerados, vacios


def excluir_campanas_canceladas(grupos):
    """
    Quita del dict de grupos las campañas cuyo PROCESO está 100% en Cancelado.
    Devuelve (grupos_filtrados, lista_de_campanas_excluidas).
    """
    vivas = {}
    excluidas = []

    for campana, filas in grupos.items():
        cancelada, canc, total, vacios = estado_cancelacion(filas)
        if cancelada:
            excluidas.append(campana)
            print(f"  [CANCELADA] '{campana}' → {canc}/{total} filas en Cancelado. Se omite.")
        else:
            vivas[campana] = filas
            if canc:
                detalle = f"  [PARCIAL] '{campana}' → {canc}/{total} en Cancelado"
                if vacios:
                    detalle += f" ({vacios} sin PROCESO)"
                print(detalle + ". Se notifica.")

    return vivas, excluidas


# ============================================================
# FILTROS MANUALES (reenvíos): por cliente y por campaña
# ============================================================
def cliente_de(filas):
    """Cliente de una campaña (se toma de la primera fila, como en todo el código)."""
    return str(filas[0][IDX["CLIENTE"]] or "SIN CLIENTE").strip()


def clientes_disponibles(grupos):
    """Lista ordenada de clientes presentes en los grupos (para mensajes de error)."""
    return sorted({cliente_de(filas) for filas in grupos.values()})


def filtrar_por_cliente(grupos, cliente):
    """
    Deja solo las campañas del cliente indicado.
    La comparación es exacta pero SIN tildes ni mayúsculas, así que da lo mismo
    escribir "Ariztía", "ariztia" o "ARIZTIA".

    OJO: es exacta a propósito. "CCU" NO arrastra "CCU Nestlé", y "Softys" NO
    arrastra "Softys Professional": son clientes distintos con destinatarios
    distintos.
    """
    if not cliente:
        return grupos
    objetivo = normalizar(cliente)
    return {
        campana: filas
        for campana, filas in grupos.items()
        if normalizar(cliente_de(filas)) == objetivo
    }


def filtrar_por_campana(grupos, campana):
    """Deja solo la campaña indicada (sin tildes ni mayúsculas)."""
    if not campana:
        return grupos
    objetivo = normalizar(campana)
    return {c: f for c, f in grupos.items() if normalizar(c) == objetivo}


# ============================================================
# ENTRADA PRINCIPAL
# ============================================================
def cargar_datos(desde=None, hasta=None, excluir_canceladas=False,
                 cliente=None, campana=None):
    """
    Lee, filtra y agrupa. Retorna (headers, grupos).

    - Un día:  cargar_datos(hoy)
    - Rango:   cargar_datos(martes, lunes)

    `cliente` y `campana` son filtros opcionales para reenvíos manuales.
    """
    if desde is None:
        desde = date.today()
    if hasta is None:
        hasta = desde

    if desde == hasta:
        print(f"Filtro: implementaciones activas el {desde.strftime('%d/%m/%Y')}")
    else:
        print(f"Filtro: implementaciones activas entre "
              f"{desde.strftime('%d/%m/%Y')} y {hasta.strftime('%d/%m/%Y')} "
              f"(solape de fechas)")

    headers, filas = leer_actividades()
    activas = filtrar_activas(filas, desde, hasta)
    print(f"Filas activas: {len(activas)}")

    # Solo en modo "un día" (actualizador, correo diario y botón):
    # sumar campañas recién terminadas que aún tienen salas pendientes.
    if desde == hasta:
        extra, resumen = terminadas_con_pendientes(filas, desde)
        ya = {(r[IDX["CAMPANA"]] or "").strip() for r in activas}
        extra = [r for r in extra if (r[IDX["CAMPANA"]] or "").strip() not in ya]
        if extra:
            activas = activas + extra
            for camp, (ter, n) in resumen.items():
                if camp not in ya:
                    print(f"[PENDIENTES] '{camp}' terminó el {ter.strftime('%d/%m/%Y')} "
                          f"pero tiene {n} sala(s) pendiente(s) → se sigue informando "
                          f"(hasta {DIAS_GRACIA_PENDIENTES} días después del término).")

    grupos = agrupar_por_campana(activas)
    print(f"Campañas encontradas ({len(grupos)}): "
          f"{', '.join(grupos.keys()) if grupos else '(ninguna)'}")

    # --- Filtros manuales (reenvíos) ---
    if cliente and grupos:
        disponibles = clientes_disponibles(grupos)
        grupos = filtrar_por_cliente(grupos, cliente)
        if not grupos:
            print(f"[AVISO] Ninguna campaña del cliente '{cliente}' en este período.")
            print(f"        Clientes con campañas activas: {', '.join(disponibles)}")
            return headers, {}
        print(f"Filtro cliente '{cliente}' → {len(grupos)} campaña(s): "
              f"{', '.join(grupos.keys())}")

    if campana and grupos:
        posibles = sorted(grupos.keys())
        grupos = filtrar_por_campana(grupos, campana)
        if not grupos:
            print(f"[AVISO] La campaña '{campana}' no está activa en este período.")
            print(f"        Campañas disponibles: {', '.join(posibles)}")
            return headers, {}
        print(f"Filtro campaña '{campana}' → {', '.join(grupos.keys())}")

    if excluir_canceladas and grupos:
        grupos, excluidas = excluir_campanas_canceladas(grupos)
        if excluidas:
            print(f"Campañas excluidas por estar 100% canceladas ({len(excluidas)}): "
                  f"{', '.join(excluidas)}")
        print(f"Campañas a notificar ({len(grupos)}): "
              f"{', '.join(grupos.keys()) if grupos else '(ninguna)'}")

    return headers, grupos


# Alias retrocompatible con el nombre viejo.
def cargar_datos_del_dia(hoy=None, excluir_canceladas=False):
    return cargar_datos(desde=hoy, excluir_canceladas=excluir_canceladas)

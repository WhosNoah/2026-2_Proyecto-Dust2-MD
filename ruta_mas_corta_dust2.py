"""
Optimización de rutas de desplazamiento en Dust II (Counter-Strike 2)
mediante teoría de grafos y el algoritmo de Dijkstra.

Materia: Matemáticas Discretas - UABC, Facultad de Ciencias Químicas e Ingeniería.

La salida del programa explica paso a paso, con cuadrículas tipo Excel (en consola y .xlsx):
  1. El modelo: nodos, aristas y la matriz de tiempos entre zonas.
  2. Cada iteración de Dijkstra: qué nodo se fija, qué vecinos se revisan,
     el cálculo de cada uno, la decisión y el estado de la cola de prioridad.
  3. La cuadrícula de iteraciones (una fila por iteración, una columna por nodo).
  4. La tabla final de distancias mínimas y nodos previos.
  5. La reconstrucción de la ruta óptima a los sitios A y B, tramo por tramo.
  6. El modelo matricial x(i,j) con salida, entrada y demanda (como en OpenSolver).
  7. Todas las rutas posibles, ordenadas por tiempo.
  8. La comparación antes y después de la optimización.

Uso:  python ruta_mas_corta_dust2.py
Requisito opcional para exportar a Excel: pip install openpyxl
"""

import heapq
import sys

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    TIENE_OPENPYXL = True
except ImportError:
    TIENE_OPENPYXL = False

# --------------------------------------------------------------------------
# 1. DATOS DEL MODELO
# --------------------------------------------------------------------------

ZONAS = {
    "S": "T Spawn",
    "Ou": "Outside Long",
    "LD": "Long Doors",
    "LA": "Long A",
    "TM": "Top Mid",
    "MID": "Mid",
    "Cat": "Catwalk",
    "CT": "CT Spawn",
    "Tun": "Upper Tunnels",
    "A": "Sitio A",
    "B": "Sitio B",
}

# Aristas no dirigidas (nodo1, nodo2, segundos). Valores ilustrativos:
# se recomienda sustituirlos por tiempos cronometrados en el juego.
ARISTAS = [
    ("S", "Ou", 6),
    ("S", "TM", 7),
    ("S", "Tun", 8),
    ("Ou", "LD", 5),
    ("LD", "LA", 6),
    ("LA", "A", 8),
    ("TM", "MID", 5),
    ("MID", "Cat", 7),
    ("MID", "CT", 9),
    ("Cat", "A", 5),
    ("CT", "A", 6),
    ("Tun", "B", 9),
]

ORIGEN = "S"
DESTINOS = ("A", "B")

# Rutas que normalmente usan los jugadores (situación "antes").
RUTA_HABITUAL = {
    "A": ["S", "Ou", "LD", "LA", "A"],  # Long
    "B": ["S", "Tun", "B"],              # Túneles
}

INF = float("inf")


def construir_grafo(aristas):
    """Convierte la lista de aristas en un diccionario de adyacencia."""
    grafo = {}
    for u, v, peso in aristas:
        if peso < 0:
            raise ValueError(f"Peso negativo en {u}-{v}: Dijkstra no lo admite.")
        grafo.setdefault(u, {})[v] = peso
        grafo.setdefault(v, {})[u] = peso
    return grafo


def fmt(valor):
    """Muestra el infinito como ∞ y los demás valores como enteros."""
    return "∞" if valor == INF else str(valor)


def nombre(nodo):
    return f"{nodo} ({ZONAS[nodo]})"


def cuadricula(encabezados, filas):
    """Imprime una cuadrícula tipo Excel con bordes continuos Unicode."""
    todas = [[str(c) for c in encabezados]] + [[str(c) for c in f] for f in filas]
    anchos = [max(len(fila[i]) for fila in todas) for i in range(len(encabezados))]

    def borde(izq, medio, der, relleno="─"):
        return izq + medio.join(relleno * (a + 2) for a in anchos) + der

    def formatear_fila(celdas, es_encabezado=False):
        partes = []
        for c, a in zip(celdas, anchos):
            if es_encabezado:
                partes.append(f" {c:^{a}} ")
            else:
                limpio = c.replace("*", "").replace("+", "").replace("%", "").strip()
                if limpio.replace(".", "", 1).isdigit() or c in ("∞", "—"):
                    partes.append(f" {c:>{a}} ")
                else:
                    partes.append(f" {c:<{a}} ")
        return "│" + "│".join(partes) + "│"

    print(borde("┌", "┬", "┐"))
    print(formatear_fila(todas[0], es_encabezado=True))
    print(borde("╞", "╪", "╡", "═"))
    for idx, f in enumerate(todas[1:]):
        print(formatear_fila(f))
        if idx < len(todas) - 2:
            print(borde("├", "┼", "┤"))
    print(borde("└", "┴", "┘"))


def titulo(texto):
    print("\n" + "=" * 76)
    print(texto)
    print("=" * 76)


# --------------------------------------------------------------------------
# 2. ALGORITMO DE DIJKSTRA (guarda un registro detallado de cada paso)
# --------------------------------------------------------------------------

def dijkstra(grafo, origen):
    """
    Devuelve (dist, previo, orden, pasos).
      dist:   menor tiempo del origen a cada nodo.
      previo: nodo anterior en el camino óptimo (para reconstruir la ruta).
      orden:  iteración en la que se fijó cada nodo.
      pasos:  registro de cada iteración, usado para explicar la salida.
    """
    if origen not in grafo:
        raise KeyError(f"El nodo origen '{origen}' no existe en el grafo.")

    dist = {nodo: INF for nodo in grafo}
    previo = {nodo: None for nodo in grafo}
    dist[origen] = 0
    cola = [(0, origen)]
    fijados = set()
    orden = {}
    pasos = []

    while cola:
        d, u = heapq.heappop(cola)
        if u in fijados:
            continue  # entrada obsoleta de la cola de prioridad
        fijados.add(u)
        orden[u] = len(fijados)

        revisiones = []
        for v, peso in grafo[u].items():
            if v in fijados:
                revisiones.append({"nodo": v, "estado": "fijado"})
                continue
            nuevo = d + peso
            actual = dist[v]
            if nuevo < actual:
                dist[v] = nuevo
                previo[v] = u
                heapq.heappush(cola, (nuevo, v))
                estado = "actualiza"
            else:
                estado = "no_mejora"
            revisiones.append(
                {"nodo": v, "peso": peso, "nuevo": nuevo,
                 "actual": actual, "estado": estado}
            )

        pendientes = sorted(
            (dist[n], n) for n in grafo if n not in fijados and dist[n] < INF
        )
        pasos.append(
            {"iter": orden[u], "nodo": u, "dist": d,
             "revisiones": revisiones, "cola": pendientes,
             "dists": dict(dist), "fijados": set(fijados),
             "cambios": {r["nodo"] for r in revisiones if r["estado"] == "actualiza"}}
        )

    return dist, previo, orden, pasos


def reconstruir_ruta(previo, destino):
    """Reconstruye la ruta origen -> destino a partir del diccionario previo."""
    ruta = []
    nodo = destino
    while nodo is not None:
        ruta.append(nodo)
        nodo = previo[nodo]
    return ruta[::-1]


# --------------------------------------------------------------------------
# 3. UTILIDADES DE ANÁLISIS
# --------------------------------------------------------------------------

def tiempo_ruta(grafo, ruta):
    """Suma los tiempos de los tramos de una ruta."""
    return sum(grafo[ruta[i]][ruta[i + 1]] for i in range(len(ruta) - 1))


def desglose_ruta(grafo, ruta):
    """Devuelve el texto 'a + b + c = total' con el tiempo de cada tramo."""
    tramos = [grafo[ruta[i]][ruta[i + 1]] for i in range(len(ruta) - 1)]
    return " + ".join(map(str, tramos)) + f" = {sum(tramos)}"


def todas_las_rutas(grafo, origen, destino):
    """Enumera todas las rutas simples (sin repetir nodos) por búsqueda en profundidad."""
    rutas = []

    def dfs(nodo, camino):
        if nodo == destino:
            rutas.append(list(camino))
            return
        for vecino in grafo[nodo]:
            if vecino not in camino:
                camino.append(vecino)
                dfs(vecino, camino)
                camino.pop()

    dfs(origen, [origen])
    return sorted(rutas, key=lambda r: tiempo_ruta(grafo, r))


def formato_ruta(ruta):
    return " -> ".join(ruta)


# --------------------------------------------------------------------------
# 4. IMPRESIÓN EXPLICADA EN CONSOLA
# --------------------------------------------------------------------------

def imprimir_modelo(grafo):
    titulo("1. MODELO: GRAFO PONDERADO NO DIRIGIDO DE DUST II")
    print("Cada zona del mapa es un NODO; cada conexión directa entre zonas es")
    print("una ARISTA; el PESO de la arista es el tiempo en segundos del tramo.")
    print(f"El grafo tiene {len(grafo)} nodos y {len(ARISTAS)} aristas.\n")
    print("Nodos:")
    for nodo, zona in ZONAS.items():
        print(f"  {nodo:<5}{zona}")
    print("\nAristas (tramo: segundos):")
    for u, v, peso in ARISTAS:
        print(f"  {u:<4} -- {v:<5}{peso} s")
    print("\nMatriz de tiempos (s) entre zonas; vacío = no hay tramo directo:\n")
    cuadricula(["Desde \\ Hasta"] + list(ZONAS),
               [[u] + [grafo[u].get(v, "") for v in ZONAS] for u in ZONAS])
    print(f"\nObjetivo: hallar el camino de menor tiempo total desde {nombre(ORIGEN)}")
    print("hasta cada sitio de bomba (A y B).")


def explicar_paso(paso):
    u, d = paso["nodo"], paso["dist"]
    print(f"\n--- Iteración {paso['iter']}: se fija {nombre(u)} con distancia {d} s ---")
    print(f"Es el nodo no fijado con menor distancia acumulada ({d} s), por lo que")
    print("ya no existe un camino más corto hacia él.")
    print("Vecinos revisados:")
    for r in paso["revisiones"]:
        v = r["nodo"]
        if r["estado"] == "fijado":
            print(f"  {nombre(v)}: ya fijado, se omite.")
        elif r["estado"] == "actualiza":
            if r["actual"] == INF:
                extra = "primer camino encontrado"
            else:
                extra = f"mejora el camino anterior de {r['actual']} s"
            print(f"  {nombre(v)}: {d} + {r['peso']} = {r['nuevo']} < {fmt(r['actual'])}"
                  f"  ->  ACTUALIZA a {r['nuevo']} s ({extra}, llegando desde {u}).")
        else:
            print(f"  {nombre(v)}: {d} + {r['peso']} = {r['nuevo']} >= {fmt(r['actual'])}"
                  f"  ->  NO MEJORA, se conserva {r['actual']} s.")
    if all(r["estado"] == "fijado" for r in paso["revisiones"]):
        print("  Sin vecinos pendientes: no hay nada que actualizar.")
    if u in DESTINOS:
        print(f"  *** {nombre(u)} es destino: su ruta óptima queda confirmada en {d} s. ***")
    if paso["cola"]:
        cola = ", ".join(f"{n} ({dist}s)" for dist, n in paso["cola"])
        print(f"Cola de prioridad al terminar: {cola}")
    else:
        print("Cola de prioridad al terminar: vacía, el algoritmo termina.")


def imprimir_iteraciones(pasos):
    titulo("2. ITERACIONES DE DIJKSTRA DESDE EL SPAWN T (S)")
    print("Cómo funciona el algoritmo:")
    print("  * Al inicio la distancia de S es 0 y la de los demás nodos es ∞.")
    print("  * En cada iteración se toma de la cola el nodo con menor distancia")
    print("    acumulada y se FIJA: su distancia ya no puede mejorar.")
    print("  * Para cada vecino no fijado se calcula: distancia del nodo fijado +")
    print("    peso del tramo. Si es menor que la distancia que tenía, se ACTUALIZA")
    print("    y se guarda de qué nodo viene (nodo previo).")
    print("  * Se repite hasta que la cola queda vacía.")
    for paso in pasos:
        explicar_paso(paso)


def imprimir_cuadricula_dijkstra(pasos):
    titulo("3. CUADRÍCULA DE ITERACIONES (una fila por iteración)")
    print("Cada celda es la mejor distancia conocida (s) al nodo de esa columna.")
    print("  *  = nodo ya fijado (distancia definitiva)")
    print("  +  = distancia actualizada en esa iteración\n")
    nodos = list(ZONAS)
    filas = [["0 (inicio)", "—", "—"] + [("0*" if n == ORIGEN else "∞") for n in nodos]]
    for p in pasos:
        fila = [p["iter"], p["nodo"], p["dist"]]
        for n in nodos:
            v = fmt(p["dists"][n])
            if n in p["fijados"]:
                v += "*"
            elif n in p["cambios"]:
                v += "+"
            fila.append(v)
        filas.append(fila)
    cuadricula(["Iter.", "Fijado", "Dist."] + nodos, filas)


def imprimir_tabla_final(dist, previo, orden):
    titulo("4. RESULTADO FINAL: DISTANCIA MÍNIMA DESDE S A CADA NODO")
    print("'Nodo previo' indica de dónde viene el camino más corto a ese nodo;")
    print("con él se reconstruye la ruta recorriéndola hacia atrás.\n")
    cuadricula(
        ["Nodo", "Zona", "Dist. mínima (s)", "Nodo previo", "Fijado en iter."],
        [[n, ZONAS[n], dist[n], previo[n] or "n/a", orden[n]]
         for n in sorted(dist, key=lambda x: orden[x])],
    )


def imprimir_rutas_optimas(grafo, dist, previo):
    titulo("5. RECONSTRUCCIÓN DE LA RUTA ÓPTIMA")
    optimas = {}
    for sitio in DESTINOS:
        ruta = reconstruir_ruta(previo, sitio)
        optimas[sitio] = ruta
        regreso = " <- ".join(reversed(ruta))
        print(f"\nSitio {sitio}:")
        print(f"  Recorrido hacia atrás con el nodo previo: {regreso}")
        cuadricula(
            ["Tramo", "Desde", "Hasta", "Tiempo (s)"],
            [[k + 1, ruta[k], ruta[k + 1], grafo[ruta[k]][ruta[k + 1]]]
             for k in range(len(ruta) - 1)]
            + [["Total", "", "", tiempo_ruta(grafo, ruta)]],
        )
        print(f"  Ruta óptima: {formato_ruta(ruta)}  ({desglose_ruta(grafo, ruta)} s)")
        assert tiempo_ruta(grafo, ruta) == dist[sitio]
    return optimas


def imprimir_modelo_matricial(grafo, optimas):
    titulo("6. MODELO MATRICIAL x(i,j) (el mismo de la hoja de cálculo / OpenSolver)")
    print("x(i,j) = 1 si el tramo i -> j forma parte de la ruta, 0 si no.")
    print("Restricción de flujo en cada nodo:  Salida - Entrada = Demanda")
    print("  (Demanda = +1 en el origen, -1 en el destino, 0 en los demás).")
    print("Función objetivo: Z = SUMAPRODUCTO(matriz de tiempos, matriz x).")
    nodos = list(ZONAS)
    for sitio in DESTINOS:
        ruta = optimas[sitio]
        usados = {(ruta[k], ruta[k + 1]) for k in range(len(ruta) - 1)}
        print(f"\nDestino {sitio}:\n")
        filas = []
        for i in nodos:
            fila = [i] + [1 if (i, j) in usados else 0 for j in nodos]
            salida = sum(1 for j in nodos if (i, j) in usados)
            entrada = sum(1 for j in nodos if (j, i) in usados)
            demanda = 1 if i == ORIGEN else (-1 if i == sitio else 0)
            cumple = "OK" if salida - entrada == demanda else "ERROR"
            filas.append(fila + [salida, entrada, salida - entrada, demanda, cumple])
        cuadricula(["Desde \\ Hasta"] + nodos +
                   ["Salida", "Entrada", "Sal.-Ent.", "Demanda", "¿Cumple?"], filas)
        z = sum(grafo[i][j] for i, j in usados)
        print(f"\nZ = SUMAPRODUCTO(tiempos, x) = {z} s   |   tramos usados = {len(usados)}")


def imprimir_todas_las_rutas(grafo):
    titulo("7. TODAS LAS RUTAS POSIBLES (ORDENADAS POR TIEMPO)")
    print("Se enumeran todas las rutas sin repetir zonas para comprobar que la")
    print("primera de cada lista es la que encontró Dijkstra.")
    for sitio in DESTINOS:
        print(f"\nHacia el sitio {sitio}:\n")
        rutas = todas_las_rutas(grafo, ORIGEN, sitio)
        cuadricula(
            ["Posición", "Ruta", "Tiempo (s)", "Observación"],
            [[pos, formato_ruta(r), tiempo_ruta(grafo, r), "ÓPTIMA" if pos == 1 else ""]
             for pos, r in enumerate(rutas, start=1)],
        )


def imprimir_comparacion(grafo, dist, optimas):
    titulo("8. COMPARACIÓN ANTES Y DESPUÉS DE LA OPTIMIZACIÓN")
    print("ANTES = ruta habitual de los jugadores (Long a A, Túneles a B).")
    print("DESPUÉS = ruta óptima encontrada por Dijkstra.\n")
    filas = []
    total_antes = total_despues = 0
    for sitio in DESTINOS:
        antes = tiempo_ruta(grafo, RUTA_HABITUAL[sitio])
        despues = dist[sitio]
        total_antes += antes
        total_despues += despues
        filas.append([sitio, formato_ruta(RUTA_HABITUAL[sitio]), antes,
                      formato_ruta(optimas[sitio]), despues, antes - despues,
                      f"{100 * (antes - despues) / antes:.1f} %"])
    ahorro = total_antes - total_despues
    filas.append(["Total", "", total_antes, "", total_despues, ahorro,
                  f"{100 * ahorro / total_antes:.1f} %"])
    cuadricula(["Destino", "Ruta antes", "Antes (s)", "Ruta después",
                "Después (s)", "Ahorro (s)", "Ahorro %"], filas)
    print(f"\nMejora total: {ahorro} s ({100 * ahorro / total_antes:.1f} % menos tiempo).")
    print("Interpretación: aunque Long parece el camino más directo, Catwalk")
    print("llega 1 s antes porque la suma de sus tramos es menor. Elegir el")
    print("tramo más corto en cada paso (voraz) llevaría por Long; Dijkstra,")
    print("al comparar rutas completas, encuentra la mejor combinación.")
    print("Nota: los tiempos son ilustrativos; con tiempos cronometrados en el")
    print("juego basta con editar ARISTAS y volver a ejecutar.")


# --------------------------------------------------------------------------
# 5. EXPORTACIÓN A ARCHIVO REAL DE EXCEL (.xlsx)
# --------------------------------------------------------------------------

def exportar_excel(grafo, pasos, dist, previo, orden, optimas, archivo="dijkstra_dust2.xlsx"):
    if not TIENE_OPENPYXL:
        print("\n[Aviso] Para generar también el archivo .xlsx instala openpyxl: pip install openpyxl")
        return

    wb = openpyxl.Workbook()
    del wb["Sheet"]

    # Paleta sobria azul marino / gris
    fill_header = PatternFill("solid", fgColor="1F4E78")
    font_header = Font(color="FFFFFF", bold=True, size=11)
    fill_zebra = PatternFill("solid", fgColor="F2F5F9")
    fill_fijado = PatternFill("solid", fgColor="D9E1F2")
    fill_actualiza = PatternFill("solid", fgColor="E2EFDA")
    fill_total = PatternFill("solid", fgColor="D9D9D9")
    font_bold = Font(bold=True)

    borde_lado = Side(border_style="thin", color="BFBFBF")
    borde = Border(left=borde_lado, right=borde_lado, top=borde_lado, bottom=borde_lado)

    def estilizar_hoja(ws, fila_inicio_datos=2, ultima_fila_total=False):
        for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column), start=1):
            for c_idx, cell in enumerate(row, start=1):
                cell.border = borde
                if r_idx == 1:
                    cell.fill = fill_header
                    cell.font = font_header
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    if ultima_fila_total and r_idx == ws.max_row:
                        cell.fill = fill_total
                        cell.font = font_bold
                    elif r_idx % 2 == 1:
                        cell.fill = fill_zebra
                    cell.alignment = Alignment(horizontal="center" if c_idx != 2 else "left", vertical="center")

        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[get_column_letter(col[0].column)].width = max(max_len + 4, 10)
        ws.freeze_panes = f"A{fila_inicio_datos}"

    nodos = list(ZONAS.keys())

    # Hoja 1: Matriz de Tiempos
    ws1 = wb.create_sheet("1_Matriz_Tiempos")
    ws1.append(["Desde \\ Hasta"] + nodos)
    for u in nodos:
        ws1.append([u] + [grafo[u].get(v, 0) if v in grafo[u] else "" for v in nodos])
    estilizar_hoja(ws1)

    # Hoja 2: Cuadrícula de Iteraciones
    ws2 = wb.create_sheet("2_Iteraciones")
    ws2.append(["Iter.", "Fijado", "Dist."] + nodos)
    ws2.append(["0 (inicio)", "—", "—"] + [("0*" if n == ORIGEN else "∞") for n in nodos])
    for p in pasos:
        fila = [p["iter"], p["nodo"], p["dist"]]
        for n in nodos:
            v = fmt(p["dists"][n])
            if n in p["fijados"]:
                v += "*"
            elif n in p["cambios"]:
                v += "+"
            fila.append(v)
        ws2.append(fila)
    estilizar_hoja(ws2)
    # Resaltar celdas fijadas y actualizadas
    for row in ws2.iter_rows(min_row=2, max_row=ws2.max_row, min_col=4):
        for cell in row:
            val = str(cell.value)
            if val.endswith("*"):
                cell.fill = fill_fijado
                cell.font = font_bold
            elif val.endswith("+"):
                cell.fill = fill_actualiza

    # Hoja 3: Resultado Final
    ws3 = wb.create_sheet("3_Resultado_Final")
    ws3.append(["Nodo", "Zona", "Dist. mínima (s)", "Nodo previo", "Fijado en iter."])
    for n in sorted(dist, key=lambda x: orden[x]):
        ws3.append([n, ZONAS[n], dist[n], previo[n] or "n/a", orden[n]])
    estilizar_hoja(ws3)

    # Hoja 4: Modelo Matricial OpenSolver (Sitio A y Sitio B)
    for sitio in DESTINOS:
        ws_m = wb.create_sheet(f"4_OpenSolver_{sitio}")
        ws_m.append(["Desde \\ Hasta"] + nodos + ["Salida", "Entrada", "Sal.-Ent.", "Demanda", "¿Cumple?"])
        ruta = optimas[sitio]
        usados = {(ruta[k], ruta[k + 1]) for k in range(len(ruta) - 1)}
        n_nodos = len(nodos)
        col_fin_x = get_column_letter(1 + n_nodos)  # ej. L

        for idx_i, i in enumerate(nodos):
            row_num = idx_i + 2
            col_i_letra = get_column_letter(2 + idx_i)
            fila_x = [1 if (i, j) in usados else 0 for j in nodos]
            demanda = 1 if i == ORIGEN else (-1 if i == sitio else 0)

            # Fórmulas reales de Excel para Salida, Entrada, Diferencia y Validación
            f_salida = f"=SUM(B{row_num}:{col_fin_x}{row_num})"
            f_entrada = f"=SUM({col_i_letra}2:{col_i_letra}{1 + n_nodos})"
            col_sal = get_column_letter(2 + n_nodos)
            col_ent = get_column_letter(3 + n_nodos)
            col_dif = get_column_letter(4 + n_nodos)
            col_dem = get_column_letter(5 + n_nodos)

            f_dif = f"={col_sal}{row_num}-{col_ent}{row_num}"
            f_ok = f'=IF({col_dif}{row_num}={col_dem}{row_num},"OK","ERROR")'

            ws_m.append([i] + fila_x + [f_salida, f_entrada, f_dif, demanda, f_ok])

        # Fila de Función Objetivo Z = SUMAPRODUCTO
        fila_z = 2 + n_nodos + 1
        ws_m.cell(row=fila_z, column=1, value="Objetivo Z (s)").font = font_bold
        ws_m.cell(
            row=fila_z,
            column=2,
            value=f"=SUMPRODUCT('1_Matriz_Tiempos'!B2:{col_fin_x}{1 + n_nodos}, B2:{col_fin_x}{1 + n_nodos})"
        ).font = font_bold
        estilizar_hoja(ws_m)

    # Hoja 5: Todas las Rutas
    ws5 = wb.create_sheet("5_Todas_Las_Rutas")
    ws5.append(["Destino", "Posición", "Ruta", "Tiempo (s)", "Observación"])
    for sitio in DESTINOS:
        rutas = todas_las_rutas(grafo, ORIGEN, sitio)
        for pos, r in enumerate(rutas, start=1):
            ws5.append([sitio, pos, formato_ruta(r), tiempo_ruta(grafo, r), "ÓPTIMA" if pos == 1 else ""])
    estilizar_hoja(ws5)

    # Hoja 6: Comparación Antes y Después
    ws6 = wb.create_sheet("6_Comparacion")
    ws6.append(["Destino", "Ruta antes", "Antes (s)", "Ruta después", "Después (s)", "Ahorro (s)", "Ahorro %"])
    for sitio in DESTINOS:
        antes = tiempo_ruta(grafo, RUTA_HABITUAL[sitio])
        despues = dist[sitio]
        ws6.append([sitio, formato_ruta(RUTA_HABITUAL[sitio]), antes,
                    formato_ruta(optimas[sitio]), despues, "=C2-E2" if sitio == "A" else "=C3-E3",
                    "=(C2-E2)/C2" if sitio == "A" else "=(C3-E3)/C3"])
    ws6.append(["Total", "", "=SUM(C2:C3)", "", "=SUM(E2:E3)", "=C4-E4", "=(C4-E4)/C4"])
    estilizar_hoja(ws6, ultima_fila_total=True)
    for r in (2, 3, 4):
        ws6.cell(row=r, column=7).number_format = "0.0%"

    wb.save(archivo)
    print(f"\n[OK] Cuadrículas exportadas correctamente a '{archivo}'.")


# --------------------------------------------------------------------------
# 6. PROGRAMA PRINCIPAL
# --------------------------------------------------------------------------

def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except AttributeError:
        pass

    grafo = construir_grafo(ARISTAS)
    dist, previo, orden, pasos = dijkstra(grafo, ORIGEN)

    imprimir_modelo(grafo)
    imprimir_iteraciones(pasos)
    imprimir_cuadricula_dijkstra(pasos)
    imprimir_tabla_final(dist, previo, orden)
    optimas = imprimir_rutas_optimas(grafo, dist, previo)
    imprimir_modelo_matricial(grafo, optimas)
    imprimir_todas_las_rutas(grafo)
    imprimir_comparacion(grafo, dist, optimas)

    # Genera también el archivo de Excel con todas las cuadrículas y fórmulas
    exportar_excel(grafo, pasos, dist, previo, orden, optimas)


if __name__ == "__main__":
    main()

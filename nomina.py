from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment

libro= Workbook()
hoja = libro.active
hoja.title= "Nomina Junio 2026"
hoja1 = libro.create_sheet("Resumen gerencial")

empleados = [
    (1000000, "Ana Visca",    "Gerente",   5000000, 1, 0, 0, 0, 0, 0, 0, 0, 0),
    (2000000, "Luis Torres",  "Analista",  2500000, 2, 0, 0, 0, 0, 0, 0, 0, 0),
    (3000000, "María López",  "Asistente", 1800000, 0, 0, 0, 0, 0, 0, 0, 0, 0),
    (4000000, "Carlos Ruiz",  "Contador",  3200000, 3, 0, 0, 0, 0, 0, 0, 0, 0),
    (5000000, "Laura Gómez",  "Diseñadora",1200000, 0, 0, 0, 0, 0, 0, 0, 0, 0),
    (6000000, "Pedro Sánchez","Vendedor",  2847000, 1, 0, 0, 0, 0, 0, 0, 0, 0),
    (7000000, "Sofía Díaz",   "Jefe RRHH", 4500000, 0, 0, 0, 0, 0, 0, 0, 0, 0),
    (8000000, "Jorge Medina",   "Supervisor", 3800000, 2, 0, 0, 0, 0, 0, 0, 0, 0),
    (9000000, "Valentina Cruz", "Recepcionista", 1500000, 0, 0, 0, 0, 0, 0, 0, 0, 0),
    (9500000, "Andrés Mora",    "Técnico",    2200000, 4, 0, 0, 0, 0, 0, 0, 0, 0),
]


hoja.column_dimensions['A'].width = 25
hoja.column_dimensions['B'].width = 25
hoja.column_dimensions['C'].width = 25
hoja.column_dimensions['D'].width = 25
hoja.column_dimensions['E'].width = 25
hoja.column_dimensions['F'].width = 25
hoja.column_dimensions['G'].width = 25
hoja.column_dimensions['H'].width = 25
hoja.column_dimensions['I'].width = 25
hoja.column_dimensions['J'].width = 25
hoja.column_dimensions['K'].width = 25
hoja.column_dimensions['L'].width = 25
hoja.column_dimensions['M'].width = 25



hoja["A1"]="Documento"
hoja["B1"]="Nombre"
hoja["C1"]="Cargo"
hoja["D1"]="Salario"
hoja["E1"]="Horas Extras"
hoja["F1"]="Auxilio Transporte"
hoja["G1"]="Valor Hora"
hoja["H1"]="Valor Hora Extra"
hoja["I1"]="Total Horas Extras"
hoja["J1"]="Devengado"
hoja["K1"]="Salud"
hoja["L1"]="Pension"
hoja["M1"]="Neto a Pagar"


formato = hoja["A1"].font.copy(bold=True, color="FFFFFF", size=10)
fondo_azul = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")  # azul oscuro
alineacion_centro = Alignment(horizontal="center", vertical="center", wrap_text=True)

borde_fino = Border(
    left=Side(style="medium", color="000000"),
    right=Side(style="medium", color="000000"),
    top=Side(style="medium", color="000000"),
    bottom=Side(style="medium", color="000000")
)

for col in ["A","B","C","D","E","F","G","H","I","J","K","L","M"]:
    celda = hoja[f"{col}1"]
    celda.font = formato
    celda.fill = fondo_azul
    celda.border = borde_fino
    celda.alignment = alineacion_centro





hoja["A1"].font=formato
hoja["B1"].font=formato
hoja["C1"].font=formato
hoja["D1"].font=formato
hoja["E1"].font=formato
hoja["F1"].font=formato
hoja["G1"].font=formato
hoja["H1"].font=formato
hoja["I1"].font=formato
hoja["J1"].font=formato
hoja["K1"].font=formato
hoja["L1"].font=formato
hoja["M1"].font=formato

empleados_procesados = []

for fila, empleado in enumerate(empleados, start=2):
    # Convertir a lista para poder modificar el valor
    empleado = list(empleado)
    
    # Si el salario (índice 3) es menor a 2847000, auxilio de transporte (índice 5) = 200000
    if empleado[3] < 2847000:
        auxilio = 200000
        empleado[5] = auxilio
    else:
        auxilio = 0  # Sin auxilio si gana más
        empleado[5]=  auxilio

    # Valor hora ordinaria
    valor_h = empleado[3] / 240
    empleado[6] = valor_h

    # Valor hora extra (25% recargo)
    valor_h_x = valor_h * 1.25
    empleado[7] = valor_h_x

    # Total horas extras pagadas = cantidad de horas extra * valor hora extra
    total_h_x = empleado[4] * valor_h_x
    empleado[8] = total_h_x

    #devengado 
    devengado= empleado[3] + auxilio + total_h_x
    empleado[9] = devengado

    #salud
    salud = devengado * 0.04
    empleado[10] = salud

    #pension 
    pesion =  devengado  * 0.04
    empleado[11] = pesion

    # neta a pagar
    neto_pagar = devengado - salud - pesion
    empleado[12]  =  neto_pagar

    columnas_dinero = {4, 6, 7, 8, 9, 10, 11, 12}  
    for columna, valor in enumerate(empleado, start=1):
        celda = hoja.cell(row=fila, column=columna, value=valor)    
        if columna in columnas_dinero:                             
            celda.number_format = '$#,##0'
    
    empleados_procesados.append(empleado) 




hoja1["A1"]="Indicador"
hoja1["B1"]="valor"
hoja1["A2"]="Total Empleados"
hoja1["A3"]="Total Nomina"
hoja1["A4"]="Total Salud Descontada"
hoja1["A5"]="Total Pension Descontada"
hoja1["A6"]="Empleado con Mayor Salario"
hoja1["A7"]="Empleado con Menor Salario"
hoja1["A8"]="Promedio Salarial"

# ─── Estilos exclusivos para Resumen Gerencial ──────────────────────────────
formato_resumen    = Font(bold=True, color="FFFFFF", size=11)  # <-- ya no usa .font.copy()
fondo_verde        = PatternFill(start_color="1E5631", end_color="1E5631", fill_type="solid")
alineacion_resumen = Alignment(horizontal="center", vertical="center", wrap_text=True)
alineacion_izq_r   = Alignment(horizontal="left", vertical="center")

borde_resumen_enc  = Border(
    left=Side(style="thick",  color="000000"),
    right=Side(style="thick", color="000000"),
    top=Side(style="thick",   color="000000"),
    bottom=Side(style="thick",color="000000")
)
borde_resumen_dato = Border(
    left=Side(style="thin",  color="000000"),
    right=Side(style="thin", color="000000"),
    top=Side(style="thin",   color="000000"),
    bottom=Side(style="thin",color="000000")
)

# ─── Definir indicadores ANTES de usarlos ───────────────────────────────────
indicadores = [
    ("Total Empleados",          len(empleados_procesados)),
    ("Total Nómina",             sum(e[12] for e in empleados_procesados)),
    ("Total Salud Descontada",   sum(e[10] for e in empleados_procesados)),
    ("Total Pensión Descontada", sum(e[11] for e in empleados_procesados)),
    ("Empleado Mayor Salario",   max(empleados_procesados, key=lambda e: e[3])[1]),
    ("Empleado Menor Salario",   min(empleados_procesados, key=lambda e: e[3])[1]),
    ("Promedio Salarial",        sum(e[3] for e in empleados_procesados) / len(empleados_procesados)),
]

# Encabezado resumen
for col, titulo in enumerate(["Indicador", "Valor"], start=1):
    celda           = hoja1.cell(row=1, column=col, value=titulo)
    celda.font      = formato_resumen
    celda.fill      = fondo_verde
    celda.border    = borde_resumen_enc
    celda.alignment = alineacion_resumen

# Filas de datos resumen
for fila, (indicador, valor) in enumerate(indicadores, start=2):
    celda_a           = hoja1.cell(row=fila, column=1, value=indicador)
    celda_a.border    = borde_resumen_dato
    celda_a.alignment = alineacion_izq_r

    celda_b           = hoja1.cell(row=fila, column=2, value=valor)
    celda_b.border    = borde_resumen_dato
    celda_b.alignment = alineacion_resumen
    if isinstance(valor, float) or (isinstance(valor, int) and fila != 2):
        celda_b.number_format = '$#,##0'


# #total empleados
# total_empleado= len(empleados)
# hoja1["B2"]=total_empleado

# #Total nomina
# total_nomina = sum(empleado[12] for empleado in empleados_procesados)
# hoja1["B3"] = total_nomina

# #Total salud descontada


# total_salud = sum(empleado[10] for empleado in empleados_procesados)
# hoja1["B4"] = total_salud

# # Total pension descontada
# total_pension = sum(empleado[11] for empleado in empleados_procesados)
# hoja1["B5"] = total_pension

# # empleado  con mayor salario

# empleado_mayor_salario = max(empleados_procesados, key=lambda e: e[3])
# hoja1["B6"] = empleado_mayor_salario[1]

# # empleado  con menor salario

# empleado_menor_salario = min(empleados_procesados, key=lambda e: e[3])
# hoja1["B7"] = empleado_menor_salario[1]

# #promedio salarial
# promedio_salarial = sum(empleado[3] for empleado in empleados_procesados) / len(empleados_procesados)
# hoja1["B8"] = promedio_salarial


hoja1.column_dimensions['A'].width = 28
hoja1.column_dimensions['B'].width = 25





libro.save("nomina_empleados.xlsx")

print("Archivo creado")
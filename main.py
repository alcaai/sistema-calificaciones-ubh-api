from fastapi import FastAPI, UploadFile, File
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse
from io import BytesIO
import os
from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# Cargar variables de entorno
load_dotenv()

app = FastAPI()

# CORS para permitir frontend React
app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "http://localhost:3000", 
        "http://127.0.0.1:3000",
        "http://localhost:3001",
        "http://127.0.0.1:3001",
        "https://sistema-calificaciones-ubh-calebs-projects-ee2cbfaa.vercel.app",
        "*"  # Permitir todos los orígenes para desarrollo
    ],
    allow_credentials=True,
    allow_methods=["GET", "POST", "PUT", "DELETE", "OPTIONS"],
    allow_headers=["*"],
)

# Endpoint de prueba
@app.get("/")
async def root():
    return {"message": "Sistema de Calificaciones - Instituto Teológico"}

@app.get("/test-cors")
async def test_cors():
    return {"message": "Sistema funcionando correctamente"}

###################################################################
# 📊 SISTEMA DE CALIFICACIONES - INSTITUTO TEOLÓGICO
###################################################################

@app.post("/upload-template")
async def upload_template(file: UploadFile = File(...)):
    """Subir el template de calificaciones del instituto"""
    try:
        contents = await file.read()
        excel_data = BytesIO(contents)
        
        # Leer Excel con openpyxl
        workbook = load_workbook(excel_data)
        sheet = workbook.active
        
        # Obtener datos de las celdas
        data = []
        headers = []
        
        # Obtener encabezados (asumiendo que están en la fila 1)
        for cell in sheet[1]:
            headers.append(cell.value if cell.value is not None else "")
        
        # Obtener datos (desde la fila 2)
        for row in sheet.iter_rows(min_row=2, values_only=True):
            row_data = {}
            for i, value in enumerate(row):
                if i < len(headers):
                    row_data[headers[i]] = value if value is not None else ""
            if any(row_data.values()):  # Solo agregar filas que no estén vacías
                data.append(row_data)
        
        return JSONResponse(content={
            "message": "Template cargado correctamente",
            "columns": headers,
            "data": data,
            "total_rows": len(data),
            "success": True
        })
        
    except Exception as e:
        return JSONResponse(content={
            "error": f"Error al procesar template: {str(e)}",
            "success": False
        })

@app.post("/save-grades")
async def save_grades(data: dict):
    """Guardar las calificaciones en el formato del instituto"""
    try:
        # Obtener datos
        grades_data = data["data"]
        materia = data.get("materia", "MATERIA PENTATEUCO")
        fecha_curso = data.get("fecha_curso", "MARZO A ABRIL 2024")
        
        # Crear el Excel con el formato exacto del instituto
        buffer = BytesIO()
        
        workbook = Workbook()
        worksheet = workbook.active
        
        # Configurar encabezados principales
        worksheet.merge_cells('A1:I1')
        worksheet['A1'] = 'UNIVERSIDAD BIBLICA HARVEST.'
        worksheet['A1'].font = Font(name='Arial', size=16, bold=True)
        worksheet['A1'].alignment = Alignment(horizontal='center', vertical='center')
        
        worksheet.merge_cells('A2:I2')
        worksheet['A2'] = 'EXTENSION : ENSENADA'
        worksheet['A2'].font = Font(name='Arial', size=12, bold=True)
        worksheet['A2'].alignment = Alignment(horizontal='center')
        
        worksheet.merge_cells('A3:I3')
        worksheet['A3'] = materia
        worksheet['A3'].font = Font(name='Arial', size=12, bold=True)
        worksheet['A3'].alignment = Alignment(horizontal='center')
        
        worksheet.merge_cells('A5:I5')
        worksheet['A5'] = 'ESTUDIANTE DE LICENCIATURA'
        worksheet['A5'].font = Font(name='Arial', size=10, bold=True)
        worksheet['A5'].alignment = Alignment(horizontal='center')
        
        worksheet.merge_cells('A6:I6')
        worksheet['A6'] = f'FECHA DEL CURSO: {fecha_curso}'
        worksheet['A6'].font = Font(name='Arial', size=10, bold=True)
        worksheet['A6'].alignment = Alignment(horizontal='center')
        
        # Configurar encabezados de la tabla (fila 8)
        headers = [
            'NO. INDIVIDUAL', 'NOMBRE:', 'APELLIDO:', '25% ASISTENCIA', 
            '25% TAREA', '25% PROYECTO', '25% EXAMEN', 'TOTAL', 'NOTA', 'OBSERVACION'
        ]
        
        # Aplicar encabezados con formato
        thin_border = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin')
        )
        
        header_fill = PatternFill(start_color='D3D3D3', end_color='D3D3D3', fill_type='solid')
        
        for col, header in enumerate(headers, 1):
            cell = worksheet.cell(row=8, column=col, value=header)
            cell.font = Font(name='Arial', size=9, bold=True)
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = thin_border
            cell.fill = header_fill
        
        # Insertar datos de estudiantes (comenzando en fila 9)
        for row_idx, student in enumerate(grades_data, 9):
            worksheet.cell(row=row_idx, column=1, value=student.get('NO.', ''))
            worksheet.cell(row=row_idx, column=2, value=student.get('NOMBRE', ''))
            worksheet.cell(row=row_idx, column=3, value=student.get('APELLIDO', ''))
            worksheet.cell(row=row_idx, column=4, value=student.get('25% ASISTENCIA', ''))
            worksheet.cell(row=row_idx, column=5, value=student.get('25% TAREA', ''))
            worksheet.cell(row=row_idx, column=6, value=student.get('25% PROYECTO', ''))
            worksheet.cell(row=row_idx, column=7, value=student.get('25% EXAMEN', ''))
            worksheet.cell(row=row_idx, column=8, value=student.get('TOTAL', ''))
            worksheet.cell(row=row_idx, column=9, value=student.get('NOTA', ''))
            worksheet.cell(row=row_idx, column=10, value=student.get('OBSERVACION', ''))
            
            # Aplicar bordes a todas las celdas de datos
            for col in range(1, 11):
                cell = worksheet.cell(row=row_idx, column=col)
                cell.border = thin_border
                cell.font = Font(name='Arial', size=9)
                cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # Ajustar ancho de columnas
        column_widths = [15, 20, 20, 15, 15, 15, 15, 12, 8, 20]
        for col, width in enumerate(column_widths, 1):
            worksheet.column_dimensions[get_column_letter(col)].width = width
        
        # Guardar en buffer
        workbook.save(buffer)
        buffer.seek(0)
        
        return JSONResponse(content={
            "file": buffer.getvalue().hex(),
            "filename": "calificaciones.xlsx",
            "success": True
        })
        
    except Exception as e:
        return JSONResponse(content={
            "error": f"Error al generar archivo: {str(e)}",
            "success": False
        })

@app.post("/calculate-totals")
async def calculate_totals(data: dict):
    """Calcular totales automáticamente"""
    try:
        grades_data = data["data"]
        
        for student in grades_data:
            # Calcular total basado en los porcentajes (usando los nombres correctos de las columnas)
            asistencia = float(student.get("25% ASISTENCIA", 0) or 0)
            tarea = float(student.get("25% TAREA", 0) or 0)
            proyecto = float(student.get("25% PROYECTO", 0) or 0)
            examen = float(student.get("25% EXAMEN", 0) or 0)
            
            # Total es la suma de todos los componentes
            total = asistencia + tarea + proyecto + examen
            student["TOTAL"] = f"{total:.2f}%"
            
            # Determinar la nota basada en el total
            if total >= 90:
                student["NOTA"] = "A"
            elif total >= 80:
                student["NOTA"] = "B" 
            elif total >= 70:
                student["NOTA"] = "C"
            elif total >= 60:
                student["NOTA"] = "D"
            else:
                student["NOTA"] = "F"
        
        return JSONResponse(content={
            "data": grades_data,
            "success": True
        })
        
    except Exception as e:
        return JSONResponse(content={
            "error": f"Error al calcular totales: {str(e)}",
            "success": False
        })

@app.post("/create-empty-template")
async def create_empty_template(data: dict):
    """Crear un template vacío basado en la cantidad de estudiantes"""
    try:
        student_count = data.get("student_count", 12)
        materia = data.get("materia", "MATERIA PENTATEUCO")
        fecha_curso = data.get("fecha_curso", "MARZO A ABRIL 2024")
        
        # Crear template con la cantidad de estudiantes especificada (formato oficial)
        template_data = []
        for i in range(student_count):
            student = {
                "NO.": "",  # Vacío para que el maestro ponga la matrícula
                "NOMBRE": "",
                "APELLIDO": "",
                "25% ASISTENCIA": 0,
                "25% TAREA": 0,
                "25% PROYECTO": 0,
                "25% EXAMEN": 0,
                "TOTAL": "0.00%",
                "NOTA": "",
                "OBSERVACION": ""
            }
            template_data.append(student)
        
        # Crear lista de columnas
        columns = ["NO.", "NOMBRE", "APELLIDO", "25% ASISTENCIA", "25% TAREA", 
                  "25% PROYECTO", "25% EXAMEN", "TOTAL", "NOTA", "OBSERVACION"]
        
        return JSONResponse(content={
            "columns": columns,
            "data": template_data,
            "success": True
        })
        
    except Exception as e:
        return JSONResponse(content={
            "error": f"Error al crear template: {str(e)}",
            "success": False
        })

###################################################################
# 📁 MANEJO BÁSICO DE ARCHIVOS EXCEL
###################################################################

@app.post("/download-excel")
async def download_excel(data: dict):
    """Descargar archivo Excel con las calificaciones"""
    try:
        grades_data = data["grades"]
        
        # Crear workbook con openpyxl
        workbook = Workbook()
        worksheet = workbook.active
        
        # Si tenemos datos, usar la primera fila para obtener las columnas
        if grades_data:
            columns = list(grades_data[0].keys())
            
            # Escribir encabezados
            for col_idx, column in enumerate(columns, 1):
                worksheet.cell(row=1, column=col_idx, value=column)
            
            # Escribir datos
            for row_idx, student in enumerate(grades_data, 2):
                for col_idx, column in enumerate(columns, 1):
                    worksheet.cell(row=row_idx, column=col_idx, value=student.get(column, ""))
        
        # Guardar en buffer
        buffer = BytesIO()
        workbook.save(buffer)
        buffer.seek(0)
        
        return JSONResponse(content={
            "file": buffer.getvalue().hex(),
            "filename": "calificaciones.xlsx",
            "success": True
        })
        
    except Exception as e:
        return JSONResponse(content={
            "error": f"Error al generar archivo: {str(e)}",
            "success": False
        })

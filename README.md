# 🚀 Backend API - Sistema de Calificaciones UBH

FastAPI backend para el Sistema de Calificaciones de Universidad Bíblica Harvest.

## 🛠️ Tecnologías

- **FastAPI** - Framework web moderno para Python
- **pandas** - Procesamiento de datos Excel
- **openpyxl** - Generación de archivos Excel
- **uvicorn** - Servidor ASGI

## 🚀 Deploy en Railway

[![Deploy on Railway](https://railway.app/button.svg)](https://railway.app/template/fastapi)

### Variables de entorno necesarias:
- `PORT` - Puerto del servidor (automático en Railway)
- `CORS_ORIGINS` - Orígenes permitidos para CORS

## 📦 Instalación Local

```bash
# Instalar dependencias
pip install -r requirements.txt

# Ejecutar servidor
uvicorn main:app --reload
```

## 🔗 Endpoints

- `GET /` - Health check
- `POST /upload-template` - Subir plantilla Excel
- `POST /create-empty-template` - Crear plantilla vacía
- `POST /save-grades` - Guardar calificaciones
- `POST /calculate-totals` - Calcular totales

## 🎯 Frontend

Frontend desplegado en: https://sistema-calificaciones-ubh-calebs-projects-ee2cbfaa.vercel.app/

---

*Universidad Bíblica Harvest - Extensión Ensenada* 🎓
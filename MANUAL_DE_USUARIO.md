# Manual de Usuario: Script de Auditoría Odoo XML-RPC

Este documento proporciona una guía técnica y funcional detallada sobre el script `odoo_audit.py`.

## 1. Objetivo del Script
El propósito de esta herramienta es **automatizar la auditoría masiva** de múltiples bases de datos de Odoo alojadas en un servidor específico. Utiliza el protocolo **XML-RPC** para conectarse remotamente, extraer información crítica de negocio (Ventas, Facturación y Facturación Electrónica) y consolidar los resultados en un reporte de Excel.

---

## 2. Requisitos Previos

> [!IMPORTANT]
> Asegúrese de tener instalado **Python 3.x** y las siguientes librerías antes de ejecutar el script.

### Librerías Necesarias
El script depende de `pandas` para el manejo de datos y `openpyxl` para la escritura de Excel.
```bash
pip install pandas openpyxl
```

### Archivos de Entrada
Debe existir un archivo llamado `list_db.xlsx` en el mismo directorio del script.
- **Formato**: Excel (.xlsx)
- **Columna Requerida**: "Base de Datos" (o "Database", "Nombre de la Base de Datos").
- **Contenido**: Lista de los nombres de las bases de datos a auditar.

---

## 3. Configuración del Script

Abra el archivo `odoo_audit.py` y localice la sección de configuración al inicio:

```python
# ==========================================
# CONFIGURATION
# ==========================================
INPUT_FILE = 'list_db.xlsx'             # Archivo de entrada
OUTPUT_FILE = 'odoo_audit_results.xlsx' # Archivo de salida

# Credenciales y Servidor
SERVER_URL = 'http://192.168.50.84:8082'  # URL del servidor Odoo (Interna/Externa)
USERNAME = 'contacto@efixpro.co'          # Usuario con permisos de lectura
PASSWORD = 'POS060320*client*'            # Contraseña o API Key
```

> [!TIP]
> Si cambia el `SERVER_URL`, el script detectará automáticamente el cambio y actualizará los registros existentes en la próxima ejecución (ver *Smart Resume*).

---

## 4. Funcionalidades Intuitivas

### 🔄 Smart Resume (Reanudación Inteligente)
El sistema es capaz de detenerse y reanudarse sin perder tiempo.
- **Si ya se procesó una DB**: El script verifica si la URL con la que se procesó es la misma que la actual.
    - **Misma URL**: Omite el proceso (ahorra tiempo).
    - **Distinta URL**: Re-procesa la base de datos para actualizar la información.
- **Beneficio**: Puede detener el script a la mitad, cambiar la URL del servidor, y al correrlo de nuevo, solo actualizará lo necesario.

### 💾 Guardado en Tiempo Real
Cada vez que se procesa una base de datos, el resultado se guarda **inmediatamente** en el Excel. No necesita esperar a que termine todo el listado para ver resultados.

### 🛡️ Protección contra Bloqueos de Archivo
Si tiene el archivo `odoo_audit_results.xlsx` abierto en Excel mientras el script intenta guardar:
1. El script **NO** se cerrará.
2. Mostrará una alerta: `[!] ERROR: Could not save... Please close the file.`
3. Reintentará cada 5 segundos hasta que usted cierre el archivo.

---

## 5. Explicación Técnica de Campos

El script extrae la siguiente información mediante llamadas `execute_kw` de XML-RPC:

| Campo Reporte | Modelo Odoo | Lógica de Extracción |
| :--- | :--- | :--- |
| **First POS Order** | `pos.order` | Busca la orden con fecha más antigua (`order='date_order asc'`). |
| **Last POS Order** | `pos.order` | Busca la orden más reciente (`order='date_order desc'`). |
| **Last Invoice** | `account.move` | Busca la última factura de cliente (`move_type='out_invoice'`) en estado *Publicado*. |
| **FE Environment** | `res.company` | Campo `fe_tipo_ambiente`. Extrae el **Nombre** si es un campo Many2one (tupla). |
| **FE Certificate** | `res.company` | Campo `fe_certificado`. Retorna **"Establecido"** si tiene valor, o **"No establecido"**. |

---

## 6. Solución de Problemas Comunes

### Error: `Connection Failed`
- **Causa**: La base de datos no existe en ese servidor, o las credenciales (usuario/contraseña) son incorrectas para esa base de datos específica.
- **Solución**: Verifique que la DB esté listada correctamente en `list_db.xlsx` y que el usuario administrador tenga acceso.

### Error: `Permission denied: 'odoo_audit_results.xlsx'`
- **Causa**: El archivo de resultados está abierto.
- **Solución**: El script entrará en modo de espera. Simplemente cierre el archivo Excel y el script continuará automáticamente.

### Error: `INPUT_FILE not found`
- **Causa**: No encuentra `list_db.xlsx`.
- **Solución**: Asegúrese de que el archivo Excel de bases de datos esté en la misma carpeta que `odoo_audit.py`.

---

## 7. Ejecución

Para correr el script, abra su terminal en la carpeta del proyecto y ejecute:

```bash
python odoo_audit.py
```

Verá una barra de progreso textual indicando qué base de datos se está procesando:
```text
Processing base_datos_1...                       [DONE]
Processing base_datos_2...                       [DONE]
Skipping base_datos_3 (already processed)...
```

# TRAZA+
### Sistema de trazabilidad y seguimiento logístico

## 1. Descripción del proyecto

TRAZA+ es una aplicación web desarrollada para apoyar el seguimiento y control de las operaciones logísticas de un Centro de Distribución (CEDI).

El proyecto surge de la necesidad de contar con una herramienta centralizada que permita consultar la información de pedidos, documentos, materiales y etapas operativas, facilitando la visibilidad de los procesos internos de distribución.

La aplicación utiliza información proveniente de archivos Excel exportados desde SAP Extended Warehouse Management (SAP EWM), permitiendo organizar y visualizar los datos mediante una interfaz orientada a las necesidades del área de operaciones.

## 2. Objetivo del proyecto

Desarrollar una herramienta de trazabilidad logística que facilite el seguimiento de los pedidos dentro del Centro de Distribución, proporcionando información organizada y accesible para mejorar el control operativo, la consulta de datos y la identificación de novedades durante el proceso de despacho.

## 3. Funcionalidades principales

- **Importación de información:** carga y procesamiento de archivos Excel provenientes de SAP EWM.
- **Consulta de pedidos:** visualización de pedidos, documentos, posiciones y materiales.
- **Identificación logística:** consulta de unidades de transporte (DT) y unidades de manipulación (UMp).
- **Ubicaciones de almacén:** representación de las ubicaciones asociadas a los registros importados.
- **Seguimiento operativo:** visualización de las etapas y estados disponibles de los pedidos.
- **Alertas y demoras:** consulta de novedades y estados identificados a partir de la información disponible.

## 4. Alcance

TRAZA+ está orientado a facilitar la consulta y el seguimiento de información logística dentro del CEDI.

Actualmente contempla la importación de extractos Excel de SAP EWM. La conexión directa con SAP EWM requiere configuración técnica, disponibilidad de servicios y autorización del área de TI.

Los estados, ubicaciones y etapas generados para escenarios de prueba se identifican como información simulada y no representan necesariamente eventos reales del sistema SAP.

## 5. Tecnologías utilizadas

- Python
- Flask
- HTML5
- CSS3
- JavaScript
- OpenPyXL
- Pandas

## 6. Instalación y ejecución

**Clonar el repositorio**

```bash
git clone URL_DEL_REPOSITORIO
cd TRAZA_PLUS
```

**Crear el entorno virtual**

```bash
python -m venv .venv
```

**Instalar dependencias**

Windows:

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

**Iniciar la aplicación**

```bash
python app.py
```

Acceder desde el navegador:

```text
http://127.0.0.1:5000
```

## 7. Despliegue en Render

**Build Command**

```bash
pip install -r requirements.txt
```

**Start Command**

```bash
gunicorn --timeout 180 --workers 1 --bind 0.0.0.0:$PORT app:app
```

## 8. Seguridad y manejo de información

- No almacenar credenciales ni contraseñas en el repositorio.
- No publicar archivos con información operativa confidencial.
- Utilizar archivos de prueba anonimizados para validaciones.
- Configurar las variables sensibles directamente en el entorno de despliegue.

---

**TRAZA+ | Trazabilidad logística para centros de distribución.**

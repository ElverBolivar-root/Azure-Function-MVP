# Azure Function MVP - Microsoft Fabric Data Agent
Este proyecto implementa una Azure Function que actúa como backend para el MVP de Agente de IA basado en Microsoft Fabric. La función recibe queries DAX del Data Agent, crea datasets dinámicos en Power BI y genera dashboards automáticamente.

## Prerrequisitos

- Python 3.8 - 3.11 (recomendado: 3.10)
- Node.js (para Azure Functions Core Tools)
Git

## Instalación
1. Instalar Azure Functions Core Tools
- bashnpm install -g azure-functions-core-tools@4 --unsafe-perm true

2. Clonar el proyecto
bashgit clone <url-del-repositorio>
cd fabric-mvp-func

3. Crear y activar entorno virtual
### Windows:
bashpython -m venv myenv
myenv\Scripts\activate

### macOS/Linux:
- bashpython3 -m venv myenv
- source myenv/bin/activate
4. Instalar dependencias (IMPORTANTE)
- En cmd pip install -r requirements.txt
Archivo requirements.txt:
txtazure-functions
requests
msal

5. Configurar variables de entorno
Crear archivo local.settings.json en la raíz del proyecto:
json{
  "IsEncrypted": false,
  "Values": {
    "AzureWebJobsStorage": "",
    "FUNCTIONS_WORKER_RUNTIME": "python",
    "TENANT_ID": "tu-tenant-id-aqui",
    "CLIENT_ID": "tu-client-id-aqui",
    "CLIENT_SECRET": "tu-client-secret-aqui",
    "PBI_WORKSPACE_ID": "0e1219ba-e898-450c-b5bb-e792605573ca",
    "PBI_TEMPLATE_REPORT_ID": "69bf69b9-739c-4c97-8ebb-e40a9affd3b8"
  }
}
(Reemplazar por los valores reales)

Ejecución
Desarrollo local
bash# Asegúrate de que el entorno virtual esté activado
myenv\Scripts\activate  # Windows
# source myenv/bin/activate  # macOS/Linux

# Ejecutar la función
- func start
La función estará disponible en:

execute-query: POST http://localhost:7071/api/execute-query
ping: GET http://localhost:7071/api/ping

## Verificar funcionamiento
- Probar el health check:
en cmd GET http://localhost:7071/api/ping
- Respuesta esperada: pong
- Uso con Postman
- URL:
POST http://localhost:7071/api/execute-query
- Headers:
Content-Type: application/json

## Body ejemplo (ventas por país):
json{
  "queryText": "EVALUATE SUMMARIZECOLUMNS(dim_customer[country], \"TotalSales\", SUMX(fact_sales, fact_sales[quantity] * fact_sales[unit_price]), \"TotalQuantity\", SUM(fact_sales[quantity]), \"UniqueCustomers\", DISTINCTCOUNT(fact_sales[customer_key]))",
  "userQuestion": "¿Cuáles son las ventas por país?",
  "templateReportId": "69bf69b9-739c-4c97-8ebb-e40a9affd3b8",
  "workspaceId": "0e1219ba-e898-450c-b5bb-e792605573ca"
}
## Body ejemplo (productos más vendidos):
json{
  "queryText": "EVALUATE TOPN(10, SUMMARIZECOLUMNS(dim_product[product_name], \"TotalQuantity\", SUM(fact_sales[quantity]), \"TotalSales\", SUMX(fact_sales, fact_sales[quantity] * fact_sales[unit_price])), [TotalQuantity], DESC)",
  "userQuestion": "¿Cuáles son los productos más vendidos?",
  "templateReportId": "69bf69b9-739c-4c97-8ebb-e40a9affd3b8",
  "workspaceId": "0e1219ba-e898-450c-b5bb-e792605573ca"
}

# Arquitectura
## Flujo principal:

- Recibe query DAX del Data Agent de Microsoft Fabric
- Ejecuta query contra el modelo semántico en Fabric
- Analiza resultados y determina estructura de datos
- Crea dataset dinámico en Power BI con los datos filtrados
- Clona reporte template y lo conecta al nuevo dataset
- Selecciona visual apropiado según tipo de datos
- Crea dashboard con el tile correcto
- Retorna URLs del reporte y dashboard

## Selección automática de visuales:

Fechas + métricas → Gráfico de líneas
1 dimensión + 1 métrica (pocas categorías) → Gráfico circular
1 dimensión + 1 métrica (muchas categorías) → Gráfico de barras
Múltiples dimensiones/métricas → Tabla

## Estructura del proyecto
fabric-mvp-func/
├── function_app.py          # Código principal de la función
├── requirements.txt         # Dependencias de Python
├── local.settings.json      # Variables de entorno (crear manualmente)
├── host.json               # Configuración de Azure Functions
├── myenv/                  # Entorno virtual (crear con python -m venv myenv)
└── README.md          
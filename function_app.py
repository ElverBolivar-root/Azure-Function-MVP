import os, json, time, logging, re
import requests
import azure.functions as func
from msal import ConfidentialClientApplication

# ----------------- Config / Logging -----------------
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

TENANT_ID = os.getenv("TENANT_ID") or os.getenv("NANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")

PBI_WORKSPACE_ID = os.getenv("PBI_WORKSPACE_ID")
PBI_TEMPLATE_REPORT_ID = os.getenv("PBI_TEMPLATE_REPORT_ID")

# Tu modelo semántico existente por defecto
DEFAULT_DATASET_ID = "1b1402ef-e6f4-44ae-a081-66a0b1d50900"

AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPE = ["https://analysis.windows.net/powerbi/api/.default"]
PBI_API = "https://api.powerbi.com/v1.0/myorg"
HTTP_TIMEOUT = (10, 90)

app = func.FunctionApp(http_auth_level=func.AuthLevel.FUNCTION)

# ----------------- Helpers -----------------
def _get_token() -> str:
    """Obtiene token de acceso (client credentials)"""
    if not (TENANT_ID and CLIENT_ID and CLIENT_SECRET):
        missing = []
        if not TENANT_ID: missing.append("TENANT_ID")
        if not CLIENT_ID: missing.append("CLIENT_ID")
        if not CLIENT_SECRET: missing.append("CLIENT_SECRET")
        raise RuntimeError(f"Faltan variables de entorno: {', '.join(missing)}")

    logger.info(f"Solicitando token para tenant: {TENANT_ID[:8]}..., client: {CLIENT_ID[:8]}...")
    cca = ConfidentialClientApplication(
        CLIENT_ID, authority=AUTHORITY, client_credential=CLIENT_SECRET
    )
    result = cca.acquire_token_for_client(scopes=SCOPE)
    if "access_token" not in result:
        logger.error(f"Error token: {result}")
        raise RuntimeError(f"Token error: {result}")
    return result["access_token"]

def _headers(token: str):
    return {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}

def _post_json(sess: requests.Session, url: str, headers: dict, body: dict) -> dict:
    logger.info(f"POST {url}")
    logger.info(f"Body: {json.dumps(body, indent=2, ensure_ascii=False)}")
    r = sess.post(url, headers=headers, json=body, timeout=HTTP_TIMEOUT)
    logger.info(f"Response status: {r.status_code}")
    if r.status_code not in (200, 201, 202):
        try:
            detail = r.json()
        except Exception:
            detail = r.text
        logger.error(f"POST {url} -> {r.status_code}: {detail}")
        raise RuntimeError(f"POST {url} -> {r.status_code}: {detail}")
    try:
        return r.json()
    except Exception:
        return {}

def _get_json(sess: requests.Session, url: str, headers: dict) -> dict:
    logger.info(f"GET {url}")
    r = sess.get(url, headers=headers, timeout=HTTP_TIMEOUT)
    logger.info(f"Response status: {r.status_code}")
    r.raise_for_status()
    try:
        return r.json()
    except Exception:
        return {}

# ----------------- FUNCIONES MVP - Data Agent y Query Execution -----------------
def _execute_query_on_fabric_model(sess: requests.Session, headers: dict, workspace_id: str, 
                                  dataset_id: str, query_text: str) -> dict:
    """
    Ejecuta query DAX real contra el modelo semántico de Fabric
    Con fallback al modelo existente si falla
    """
    logger.info(f"Ejecutando query DAX contra modelo: {dataset_id}")
    logger.info(f"Query: {query_text[:300]}...")
    
    query_url = f"{PBI_API}/groups/{workspace_id}/datasets/{dataset_id}/executeQueries"
    
    query_body = {
        "queries": [
            {
                "query": query_text
            }
        ],
        "serializerSettings": {
            "includeNulls": True
        }
    }
    
    try:
        logger.info("Intentando ejecutar query DAX contra modelo semántico...")
        query_result = _post_json(sess, query_url, headers, query_body)
        logger.info("Query ejecutada exitosamente contra modelo existente")
        
        # Verificar estructura de respuesta
        if query_result.get("results") and len(query_result["results"]) > 0:
            result_data = query_result["results"][0]
            logger.info(f"Datos obtenidos: {len(result_data.get('tables', []))} tablas")
            
            return {
                "datasetId": dataset_id,
                "queryResults": result_data,
                "queryExecuted": True,
                "success": True,
                "method": "real_query_execution"
            }
        else:
            logger.warning("Query no retornó resultados")
            return {
                "datasetId": dataset_id,
                "queryResults": None,
                "queryExecuted": True,
                "success": False,
                "error": "No se obtuvieron resultados",
                "method": "real_query_execution"
            }
            
    except Exception as e:
        logger.warning(f"Error ejecutando query real contra modelo existente: {str(e)}")
        logger.info("FALLBACK: usando modelo existente sin ejecutar query nueva")
        
        # FALLBACK: usar modelo existente sin query nueva (modo compatibilidad)
        return {
            "datasetId": dataset_id,
            "queryResults": None,
            "queryExecuted": False,
            "success": True,  # Éxito porque usamos el modelo existente
            "error": str(e),
            "fallback": True,
            "method": "existing_model_fallback"
        }

def _simulate_query_results_from_dax(query_text):
    """
    Simula resultados basados en el tipo de query DAX (fallback)
    """
    query_lower = query_text.lower()
    
    if "country" in query_lower:
        # Simular datos por país
        return {
            "rows": [
                {"Country": "United Kingdom", "TotalSales": 8910065.18, "TotalQuantity": 4263829, "UniqueCustomers": 4372},
                {"Country": "Germany", "TotalSales": 221698.21, "TotalQuantity": 117448, "UniqueCustomers": 95},
                {"Country": "France", "TotalSales": 197403.90, "TotalQuantity": 110480, "UniqueCustomers": 87},
                {"Country": "Spain", "TotalSales": 54774.60, "TotalQuantity": 26824, "UniqueCustomers": 31}
            ]
        }
    elif "description" in query_lower or "product" in query_lower:
        # Simular datos por producto
        return {
            "rows": [
                {"Description": "WHITE HANGING HEART T-LIGHT HOLDER", "TotalQuantity": 2369, "TotalSales": 168469.60},
                {"Description": "REGENCY CAKESTAND 3 TIER", "TotalQuantity": 2200, "TotalSales": 135500.00},
                {"Description": "JUMBO BAG RED RETROSPOT", "TotalQuantity": 2159, "TotalSales": 4506.48},
                {"Description": "PARTY BUNTING", "TotalQuantity": 1727, "TotalSales": 4267.73}
            ]
        }
    else:
        # Datos por defecto
        return {
            "rows": [
                {"Country": "United Kingdom", "TotalSales": 8910065.18, "TotalQuantity": 4263829, "UniqueCustomers": 4372}
            ]
        }

def _extract_real_data_from_query_result(query_results):
    """
    Extrae datos reales de la respuesta de la query DAX - DINÁMICO
    """
    if not query_results or "tables" not in query_results:
        logger.warning("No hay datos en la respuesta de la query")
        return {"rows": []}
    
    table = query_results["tables"][0]
    rows = table.get("rows", [])
    
    logger.info(f"Extrayendo {len(rows)} filas de datos reales")
    logger.info(f"Estructura de la primera fila: {rows[0] if rows else 'Sin filas'}")
    
    formatted_rows = []
    for i, row in enumerate(rows):
        # Crear objeto dinámico basado en el número de columnas
        formatted_row = {}
        
        if isinstance(row, list):
            for col_idx, value in enumerate(row):
                col_name = f"Column_{col_idx}"
                formatted_row[col_name] = value if value is not None else ""
        else:
            logger.warning(f"Fila {i} no es una lista: {type(row)}")
            continue
            
        formatted_rows.append(formatted_row)
    
    logger.info(f"Datos extraídos exitosamente: {len(formatted_rows)} filas")
    logger.info(f"Ejemplo de fila extraída: {formatted_rows[0] if formatted_rows else 'Sin datos'}")
    
    return {"rows": formatted_rows}

def _create_compatible_dataset_from_query(sess, headers, workspace_id, query_text, dataset_name, source_dataset_id):
    """
    Crea dataset compatible con estructura similar al original
    """
    logger.info(f"Creando dataset compatible: {dataset_name}")
    
    # Ejecutar query contra modelo existente
    print(f"________________    # Ejecutar query contra modelo existente")

    query_result = _execute_query_on_fabric_model(
        sess, headers, workspace_id, source_dataset_id, query_text
    )
    
    # Extraer o simular datos según el resultado
    data = {}
    if query_result["success"] and query_result.get("queryResults"):
        data = _extract_real_data_from_query_result(query_result["queryResults"])
        print("Usando datos reales de la query")
    # else:
    #     data = _simulate_query_results_from_dax(query_text)
    #     print("Usando datos simulados (fallback)")
    
    if not data["rows"]:
        raise RuntimeError("No se pueden crear datasets vacíos")
    
    # Crear dataset con MÚLTIPLES TABLAS como el original
    dataset_body = {
        "name": dataset_name,
        "defaultMode": "Push",
        "tables": [
            {
                "name": "dim_customer",
                "columns": [
                    {"name": "country", "dataType": "String"},
                    {"name": "customer_key", "dataType": "Int64"}
                ]
            },
            {
                "name": "fact_sales", 
                "columns": [
                    {"name": "quantity", "dataType": "Int64"},
                    {"name": "unit_price", "dataType": "Double"},
                    {"name": "customer_key", "dataType": "Int64"}
                ]
            }
        ]
    }
    
    dataset_url = f"{PBI_API}/groups/{workspace_id}/datasets"
    dataset_resp = _post_json(sess, dataset_url, headers, dataset_body)
    dataset_id = dataset_resp["id"]
    
    time.sleep(3)
    
    # Insertar datos en cada tabla
    for i, row in enumerate(data["rows"]):
        # dim_customer
        country_value = row.get("Column_0", "Unknown")
        customer_data = [{"country": str(country_value), "customer_key": i+1}]
        customer_url = f"{PBI_API}/groups/{workspace_id}/datasets/{dataset_id}/tables/dim_customer/rows"
        _post_json(sess, customer_url, headers, {"rows": customer_data})
        
        # fact_sales  
        total_sales = float(row.get("Column_1", 0))
        total_quantity = max(row.get("Column_1", 1), 1)
        unit_price = total_sales / total_quantity
        
        sales_data = [{
            "quantity": total_quantity,
            "unit_price": unit_price,
            "customer_key": i+1
        }]
        sales_url = f"{PBI_API}/groups/{workspace_id}/datasets/{dataset_id}/tables/fact_sales/rows"
        _post_json(sess, sales_url, headers, {"rows": sales_data})
    
    print(f"Dataset poblado con {len(data['rows'])} registros")
    # Extraer o simular datos según el resultado
    # if query_result["success"] and query_result.get("queryResults"):
    #     data = _extract_real_data_from_query_result(query_result["queryResults"])
    #     print("Usando datos reales de la query")
    # else:
    #     print(f"Error en query: {query_result.get('error', 'Sin error específico')}")
    #     raise RuntimeError("No se pudieron obtener datos reales de la query DAX")
    return dataset_id


# ----------------- Rutas -----------------
@app.route(route="ping", methods=["GET"])
def ping(req: func.HttpRequest) -> func.HttpResponse:
    print("Algo")
    return func.HttpResponse("pong", mimetype="text/plain", status_code=200)

log_file = os.path.join(os.getcwd(), "function.log")
logging.basicConfig(
    level=logging.DEBUG,               # nivel mínimo de log
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(log_file, mode="a", encoding="utf-8"),
        logging.StreamHandler()        # sigue mostrando en consola
    ]
)


@app.route(route="execute-query", methods=["POST"])
def execute_query(req: func.HttpRequest) -> func.HttpResponse:
    """
    MVP con Data Agent real de Microsoft Fabric + Fallback
    
    Payload esperado desde Copilot Studio:
    {
      "queryText": "EVALUATE SUMMARIZECOLUMNS(...)",  // Query del Data Agent
      "userQuestion": "¿Cuáles son las ventas por país?",  // Para logging
      "templateReportId": "guid",
      "workspaceId": "guid"
    }
    """
    print(f"Procesando _______________________________FAbric")
    try:
        payload = req.get_json()
        print(f"Request payload: {json.dumps(payload, indent=2, ensure_ascii=False)}")
    except ValueError:
        payload = {}

    try:
        # Validaciones básicas
        query_text = payload.get("queryText")
        if not query_text:
            return func.HttpResponse(json.dumps({
                "ok": False, 
                "error": "queryText es requerido - debe venir del Data Agent de Fabric"
            }), mimetype="application/json", status_code=400)
        
        user_question = payload.get("userQuestion", "")
        template_report_id = payload.get("templateReportId") or PBI_TEMPLATE_REPORT_ID
        workspace_id = payload.get("workspaceId") or PBI_WORKSPACE_ID
        
        if not template_report_id:
            return func.HttpResponse(json.dumps({"ok": False, "error": "Falta templateReportId"}),
                                     mimetype="application/json", status_code=400)
        if not workspace_id:
            return func.HttpResponse(json.dumps({"ok": False, "error": "Falta workspaceId"}),
                                     mimetype="application/json", status_code=400)

        print(f"Procesando query del Data Agent de Fabric")
        logger.info(f"Pregunta original: {user_question}")
        logger.info(f"Query DAX: {query_text[:200]}...")

        # Auth + sesión
        token = _get_token()
        headers = _headers(token)
        sess = requests.Session()

        # Crear dataset compatible (con fallback incorporado)
        dataset_name = f"Fabric_Compatible_{int(time.time())}"
        logger.info(f"+++++++++++++++++++++++++++++++++++++++++")
        logger.info(f"+++++++++++++++++++++++++++++++++++++++++")
        logger.info(f"+++++++++++++++++++++++++++++++++++++++++")
        logger.info(f"+++++++++++++++++++++++++++++++++++++++++")
        logger.info(f"+++++++++++++++++++++++++++++++++++++++++")
        dataset_id = _create_compatible_dataset_from_query(
            sess, headers, workspace_id, query_text, dataset_name, DEFAULT_DATASET_ID
        )

        print(f"Dataset a usar: {dataset_id}")
        print("___"*100)
        # Resto del flujo igual que el original
        dashboard_name = payload.get("dashboardName") or f"Fabric_Dashboard_{int(time.time())}"

        # 1) Clonar reporte
        clone_url = f"{PBI_API}/groups/{workspace_id}/reports/{template_report_id}/Clone"
        cloned = _post_json(sess, clone_url, headers, {
            "name": f"Fabric_Report_{int(time.time())}",
            "targetWorkspaceId": workspace_id
        })
        cloned_report_id = cloned["id"]
        logger.info(f"Report clonado: {cloned_report_id}")
        print("Repo clonado"*10)
        
         # 3) Resolver páginas del reporte clonado
        pages_resp = _get_json(sess, f"{PBI_API}/groups/{workspace_id}/reports/{cloned_report_id}/pages", headers)
        pages = pages_resp.get("value", [])
        if not pages:
            return func.HttpResponse(json.dumps({"ok": False, "error": "El reporte clonado no tiene páginas visibles."}),
                                     mimetype="application/json", status_code=400)
        print ("paso3")
        
         # 4) Crear dashboard
        dash_url = f"{PBI_API}/groups/{workspace_id}/dashboards"
        dashboard = _post_json(sess, dash_url, headers, {"name": dashboard_name})
        dashboard_id = dashboard["id"]
        logger.info(f"Dashboard creado: {dashboard_id}")
        print("paso 4")
        
        # 5) Crear tile con la primera página
        tiles_url = f"{PBI_API}/groups/{workspace_id}/dashboards/{dashboard_id}/tiles"
        tile_body = {
            "reportId": cloned_report_id,
            "datasetId": dataset_id,
            # "reportSection": pages[0]["name"]
        }
        # 2) Rebind al dataset
        rebind_url = f"{PBI_API}/groups/{workspace_id}/reports/{cloned_report_id}/Rebind"
        _post_json(sess, rebind_url, headers, {"datasetId": dataset_id})
        logger.info("Report rebind exitoso")

       
       
        
        
        try:
            tile = _post_json(sess, tiles_url, headers, tile_body)
            print("tile", tile)
            created_tiles = [tile.get("id")] if tile.get("id") else []
            print(f"Tile creado exitosamente: {created_tiles}")
        except Exception as tile_error:
            print(f"Error creando tile: {str(tile_error)}")
            # Intento alternativo sin datasetId
            try:
                alt_body = {
                    "reportId": cloned_report_id,
                    "reportSection": pages[0]["name"]
                }
                tile = _post_json(sess, tiles_url, headers, alt_body)
                created_tiles = [tile.get("id")] if tile.get("id") else []
                logger.info(f"Tile creado en segundo intento: {created_tiles}")
            except:
                created_tiles = []
                logger.error("No se pudo crear el tile")

        # Respuesta final
        result = {
            "ok": True,
            "headers" : headers,
            "workspaceId": workspace_id,
            "datasetId": dataset_id,
            "clonedReportId": cloned_report_id,
            "dashboardId": dashboard_id,
            "tileIds": created_tiles,
            "dataSource": "fabric_data_agent_with_fallback",
            "originalQuery": query_text[:200] + "..." if len(query_text) > 200 else query_text,
            "originalQuestion": user_question,
            "reportUrl": f"https://app.powerbi.com/groups/{workspace_id}/reports/{cloned_report_id}",
            "dashboardUrl": f"https://app.powerbi.com/groups/{workspace_id}/dashboards/{dashboard_id}",
            "flow": "Teams → Copilot → Data Agent → Azure Function → Power BI"
        }

        logger.info(f"Proceso completado exitosamente")
        return func.HttpResponse(json.dumps(result, indent=2), mimetype="application/json", status_code=200)

    except Exception as e:
        logger.exception("Error en execute-query")
        return func.HttpResponse(json.dumps({"ok": False, "error": str(e)}),
                                 mimetype="application/json", status_code=500)
        
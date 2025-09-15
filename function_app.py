import os, json, time, logging, re
import requests
import azure.functions as func
from msal import ConfidentialClientApplication

# ----------------- Config / Logging -----------------
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

TENANT_ID = os.getenv("TENANT_ID") 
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


# ----------------- Rutas -----------------
@app.route(route="ping", methods=["GET"])
def ping(req: func.HttpRequest) -> func.HttpResponse:
    return func.HttpResponse("pong", mimetype="text/plain", status_code=200)

def _normalize_executequeries_result(query_result: dict) -> dict:
    results = (query_result or {}).get("results", [])
    tables = results[0].get("tables", []) if results else []
    if not tables: return {"columns": [], "rows": []}
    t = tables[0]
    cols = t.get("columns", [])
    names = [c.get("name") for c in cols]
    rows_out = []
    for r in t.get("rows", []):
        if isinstance(r, dict):
            rows_out.append({k: r.get(k) for k in names})
        elif isinstance(r, (list, tuple)):
            rows_out.append(dict(zip(names, r)))
        else:
            rows_out.append({(names[0] if names else "value"): str(r)})
    return {"columns": cols, "rows": rows_out}

def _map_type(datatype: str) -> str:
    m = {"string":"String","int64":"Int64","int":"Int64","double":"Double","float":"Double","decimal":"Double","datetime":"DateTime","date":"DateTime","boolean":"Boolean"}
    return m.get((datatype or "").lower(), "String")

TABLE_NAME = "QueryResults"  # o por ENV si quieres evitar hardcode

def _create_dynamic_dataset(sess, headers, workspace_id, normalized, dataset_name=None) -> str:
    cols = [{"name": c["name"], "dataType": _map_type(c.get("dataType"))} for c in normalized.get("columns", [])]
    if not cols: raise RuntimeError("No hay columnas para dataset dinámico.")
    body = {"name": dataset_name or f"Dynamic_{int(time.time())}",
            "defaultMode":"Push","tables":[{"name": TABLE_NAME, "columns": cols}]}
    ds = _post_json(sess, f"{PBI_API}/groups/{workspace_id}/datasets", headers, body)
    dataset_id = ds.get("id") or ""
    rows = normalized.get("rows", [])
    if rows:
        insert_url = f"{PBI_API}/groups/{workspace_id}/datasets/{dataset_id}/tables/{TABLE_NAME}/rows"
        _post_json(sess, insert_url, headers, {"rows": rows})
    return dataset_id

def _suggest_visual_type(normalized: dict) -> str:
    cols = normalized.get("columns", [])
    rows = normalized.get("rows", [])
    names = [c.get("name","") for c in cols]
    if any("date" in n.lower() or "time" in n.lower() for n in names): return "line"
    if len(cols) == 2: return "pie" if len(rows) <= 6 else "bar"
    if len(cols) > 3: return "table"
    return "bar"

PAGEIDS = {
  "bar": "23af0605b0da9c1b9549",
  "pie": "87947bec56c0048dd09d",
  "line": "a4cfbbeaf5119d46ce94",
  "table": "f591e1cd4f1daf1cf13f"
}

def _create_dynamic_tile(sess, headers, workspace_id, cloned_report_id, dataset_id, normalized, dashboard_name=None):
    # Elegir tipo de visual en base al resultado
    visual_choice = _suggest_visual_type(normalized)
    page_id = PAGEIDS.get(visual_choice) or PAGEIDS["table"]

    # Crear dashboard
    d_url = f"{PBI_API}/groups/{workspace_id}/dashboards"
    d_body = {"name": dashboard_name or f"Dashboard {visual_choice.title()} {int(time.time())}"}
    dash = _post_json(sess, d_url, headers, d_body)
    dashboard_id = dash.get("id")

    # Intento 1: crear tile SOLO con reportSection (sin visualId)
    tiles_url = f"{PBI_API}/groups/{workspace_id}/dashboards/{dashboard_id}/tiles"
    base_body = {
        "reportId": cloned_report_id,
        "datasetId": dataset_id,
        "reportSection": page_id
    }
    try:
        tile = _post_json(sess, tiles_url, headers, base_body)
        return {"dashboardId": dashboard_id, "tileId": tile.get("id"), "visualChoice": visual_choice}
    except Exception as e:
        logger.warning(f"Tile sin visualId falló: {e}. Probando con visualId...")

    # Intento 2: si el Service lo exige, buscamos el primer visual de la página y reintentamos
    try:
        vresp = _get_json(sess, f"{PBI_API}/groups/{workspace_id}/reports/{cloned_report_id}/pages/{page_id}/visuals", headers)
        visuals = vresp.get("value", [])
        if not visuals:
            raise RuntimeError("No hay visuals en la página seleccionada")
        visual_id = visuals[0]["name"]  # primer visual de la página
        body_with_visual = dict(base_body, **{"visualId": visual_id})
        tile = _post_json(sess, tiles_url, headers, body_with_visual)
        return {"dashboardId": dashboard_id, "tileId": tile.get("id"), "visualChoice": visual_choice}
    except Exception as e2:
        logger.error(f"No se pudo crear el tile ni con visualId: {e2}")
        return {"dashboardId": dashboard_id, "tileId": None, "visualChoice": "fallback"}




@app.route(route="execute-query", methods=["POST"])
def execute_query(req: func.HttpRequest) -> func.HttpResponse:
    """
    Data Agent de Fabric -> ejecuta query real, crea dataset dinámico con columnas/filas reales,
    clona el reporte apuntándolo al dataset nuevo y crea un tile según el tipo sugerido.
    """
    try:
        try:
            payload = req.get_json()
            logger.info(f"Request payload: {json.dumps(payload, indent=2, ensure_ascii=False)}")
        except ValueError:
            payload = {}

        # ----------------- Validaciones básicas -----------------
        query_text = payload.get("queryText")
        if not query_text:
            return func.HttpResponse(json.dumps({
                "ok": False,
                "error": "queryText es requerido - debe venir del Data Agent de Fabric"
            }), mimetype="application/json", status_code=400)

        user_question = payload.get("userQuestion", "")
        template_report_id = payload.get("templateReportId") or PBI_TEMPLATE_REPORT_ID
        workspace_id = payload.get("workspaceId") or PBI_WORKSPACE_ID
        dashboard_name = payload.get("dashboardName") or f"Fabric_Dashboard_{int(time.time())}"

        if not template_report_id:
            return func.HttpResponse(json.dumps({"ok": False, "error": "Falta templateReportId"}),
                                     mimetype="application/json", status_code=400)
        if not workspace_id:
            return func.HttpResponse(json.dumps({"ok": False, "error": "Falta workspaceId"}),
                                     mimetype="application/json", status_code=400)

        logger.info("Procesando query del Data Agent de Fabric")
        logger.info(f"Pregunta original: {user_question}")
        logger.info(f"Query DAX: {query_text[:200]}...")

        # ----------------- Auth + sesión -----------------
        token = _get_token()
        headers = _headers(token)
        sess = requests.Session()

        # ----------------- 1) Ejecutar query real en el semantic model -----------------
        query_exec = _execute_query_on_fabric_model(sess, headers, workspace_id, DEFAULT_DATASET_ID, query_text)
        if not (query_exec.get("success") and query_exec.get("queryResults")):
            # Si no hay resultados reales, corta con error claro (o aquí podrías hacer fallback si lo deseas)
            return func.HttpResponse(
                json.dumps({"ok": False, "error": "executeQueries no devolvió resultados"}),
                mimetype="application/json", status_code=400
            )

        # OJO: _normalize_executequeries_result espera {"results":[...]}
        normalized = _normalize_executequeries_result({"results": [ query_exec["queryResults"] ]})
        if not normalized.get("columns"):
            return func.HttpResponse(
                json.dumps({"ok": False, "error": "La query no devolvió columnas utilizables."}),
                mimetype="application/json", status_code=400
            )

        # ----------------- 2) Crear dataset dinámico con columnas/filas reales -----------------
        dataset_name = f"Dynamic_{int(time.time())}"
        dataset_id = _create_dynamic_dataset(sess, headers, workspace_id, normalized, dataset_name)
        logger.info(f"Dataset dinámico creado: {dataset_id}")

        # ----------------- 3) Clonar el reporte apuntándolo al dataset dinámico -----------------
        clone_url = f"{PBI_API}/groups/{workspace_id}/reports/{template_report_id}/Clone"
        cloned = _post_json(sess, clone_url, headers, {
            "name": f"Fabric_Report_{int(time.time())}",
            "targetWorkspaceId": workspace_id,
            "targetDatasetId": dataset_id  # clave para evitar rebind dudoso
        })
        cloned_report_id = cloned["id"]
        logger.info(f"Reporte clonado: {cloned_report_id}")

        # ----------------- 4) Crear tile dinámico según el tipo sugerido -----------------
        try:
            tile_info = _create_dynamic_tile(sess, headers, workspace_id, cloned_report_id, dataset_id, normalized, dashboard_name)
            created_tiles = [tile_info["tileId"]] if tile_info.get("tileId") else []
            dashboard_id = tile_info["dashboardId"]
            visual_choice = tile_info.get("visualChoice")
            logger.info(f"Tile dinámico creado: {created_tiles} | visual: {visual_choice}")
        except Exception as tile_err:
            logger.warning(f"Fallo creando tile dinámico: {tile_err}. Intentando fallback con primera página...")

            # Fallback: crear dashboard básico y tile con la primera página
            pages_resp = _get_json(sess, f"{PBI_API}/groups/{workspace_id}/reports/{cloned_report_id}/pages", headers)
            pages = pages_resp.get("value", [])
            if not pages:
                return func.HttpResponse(json.dumps({"ok": False, "error": "El reporte clonado no tiene páginas visibles."}),
                                         mimetype="application/json", status_code=400)

            dash = _post_json(sess, f"{PBI_API}/groups/{workspace_id}/dashboards", headers, {"name": dashboard_name})
            dashboard_id = dash["id"]

            tiles_url = f"{PBI_API}/groups/{workspace_id}/dashboards/{dashboard_id}/tiles"
            tile_body = {
                "reportId": cloned_report_id,
                "datasetId": dataset_id,
                "reportSection": pages[0]["name"]
            }
            try:
                tile = _post_json(sess, tiles_url, headers, tile_body)
                created_tiles = [tile.get("id")] if tile.get("id") else []
            except Exception as tile_err2:
                logger.warning(f"Fallback de tile con datasetId falló: {tile_err2}. Probando sin datasetId...")
                alt_body = {"reportId": cloned_report_id, "reportSection": pages[0]["name"]}
                try:
                    tile = _post_json(sess, tiles_url, headers, alt_body)
                    created_tiles = [tile.get("id")] if tile.get("id") else []
                except Exception as tile_err3:
                    created_tiles = []
                    logger.error(f"No se pudo crear el tile en fallback: {tile_err3}")
            visual_choice = "fallback"

        # ----------------- Respuesta final -----------------
        result = {
            "ok": True,
            "mode": "dynamic",
            "visualChoice": visual_choice,
            "workspaceId": workspace_id,
            "datasetId": dataset_id,
            "clonedReportId": cloned_report_id,
            "dashboardId": dashboard_id,
            "tileIds": created_tiles,
            "dataSource": "fabric_data_agent_dynamic",
            "originalQuery": query_text[:200] + "..." if len(query_text) > 200 else query_text,
            "originalQuestion": user_question,
            "reportUrl": f"https://app.powerbi.com/groups/{workspace_id}/reports/{cloned_report_id}",
            "dashboardUrl": f"https://app.powerbi.com/groups/{workspace_id}/dashboards/{dashboard_id}",
            "flow": "Teams → Copilot → Data Agent → Azure Function → Power BI"
        }
        logger.info("Proceso completado exitosamente")
        return func.HttpResponse(json.dumps(result, indent=2), mimetype="application/json", status_code=200)

    except Exception as e:
        logger.exception("Error en execute-query")
        return func.HttpResponse(json.dumps({"ok": False, "error": str(e)}),
                                 mimetype="application/json", status_code=500)

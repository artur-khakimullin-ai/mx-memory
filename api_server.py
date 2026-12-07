import os
import json
from typing import Optional
from fastapi import FastAPI, Header, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from mx_memory import MXMemory

app = FastAPI(
    title="MX-Memory REST API & MCP Bridge",
    description="Детерминированная память на CPU без GPU и галлюцинаций LLM (ФИПС № 2026600164)",
    version="5.0.0"
)
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"]
)
mem = MXMemory("mx_memory_v4.db")
API_TOKEN = os.getenv("MX_API_KEY", "")

def _check_auth(x_api_key: Optional[str]):
    if API_TOKEN and x_api_key != API_TOKEN:
        raise HTTPException(status_code=401, detail="Неверный ключ доступа X-API-Key")

class AddMemoryReq(BaseModel):
    text: str
    user_id: str = "default"
    doc_name: str = "API_Import"

class SearchMemoryReq(BaseModel):
    query: str
    user_id: str = "default"
    must_words: str = ""
    cond_filter: str = "Все"
    limit: int = 10

@app.get("/health")
def health_check():
    return {"status": "ok", "engine": "MX-Memory CPU-Only (FIPS 2026600164)", "version": "5.0.0"}

@app.post("/v1/memory/add")
def api_add_memory(req: AddMemoryReq, x_api_key: Optional[str] = Header(default=None)):
    _check_auth(x_api_key)
    res = mem.add(req.text, user_id=req.user_id, doc_name=req.doc_name)
    return {"status": "saved", "count": len(res), "quintuplets": res}

@app.post("/v1/memory/search")
def api_search_memory(req: SearchMemoryReq, x_api_key: Optional[str] = Header(default=None)):
    _check_auth(x_api_key)
    hits = mem.search(req.query, user_id=req.user_id, must_words=req.must_words, cond_filter=req.cond_filter, limit=req.limit)
    return {"status": "ok", "count": len(hits), "results": hits}

@app.get("/v1/memory/history/{user_id}")
def api_history(user_id: str, x_api_key: Optional[str] = Header(default=None)):
    _check_auth(x_api_key)
    return {"user_id": user_id, "history": mem.history(user_id=user_id)}

@app.get("/v1/memory/passports/{user_id}")
def api_passports(user_id: str, x_api_key: Optional[str] = Header(default=None)):
    _check_auth(x_api_key)
    rows = mem.conn.execute(
        "SELECT doc_name, region_name, work_location, contract_year, contractor, signer, reg_year, company_age, region_code, deal_amount, updated_at FROM contract_passports WHERE user_id=? ORDER BY id DESC",
        (user_id,)
    ).fetchall()
    items = [
        {
            "doc_name": r[0], "doc_type": r[1], "signing_place": r[2],
            "contract_year": r[3], "contractor": r[4], "signer": r[5],
            "reg_year": r[6], "company_age": r[7], "region_code": r[8],
            "deal_amount": r[9] or 0.0, "updated_at": r[10]
        }
        for r in rows
    ]
    return {"user_id": user_id, "count": len(items), "passports": items}

@app.post("/mcp")
def mcp_endpoint(payload: dict, x_api_key: Optional[str] = Header(default=None)):
    """Стандартный JSON-RPC 2.0 мост Model Context Protocol (MCP) для ИИ-агентов."""
    _check_auth(x_api_key)
    rpc_id = payload.get("id", 1)
    method = payload.get("method", "")
    params = payload.get("params", {})
    if method == "initialize":
        return {"jsonrpc": "2.0", "id": rpc_id, "result": {"protocolVersion": "2024-11-05", "serverInfo": {"name": "mx-memory-mcp", "version": "5.0.0"}, "capabilities": {"tools": {}}}}
    if method == "tools/list":
        return {"jsonrpc": "2.0", "id": rpc_id, "result": {"tools": [
            {"name": "mx_memory_search", "description": "Детерминированный поиск фактов и регламентов по смыслу, условиям и паспортам договоров без галлюцинаций", "inputSchema": {"type": "object", "properties": {"query": {"type": "string"}, "user_id": {"type": "string"}}, "required": ["query"]}},
            {"name": "mx_memory_add", "description": "Компиляция текста документа в квинтуплеты с паспортом и проверкой противоречий на CPU", "inputSchema": {"type": "object", "properties": {"text": {"type": "string"}, "user_id": {"type": "string"}, "doc_name": {"type": "string"}}, "required": ["text"]}}
        ]}}
    if method == "tools/call":
        t_name = params.get("name", "")
        args = params.get("arguments", {})
        if t_name == "mx_memory_search":
            res = mem.search(args.get("query", ""), user_id=args.get("user_id", "default"))
            return {"jsonrpc": "2.0", "id": rpc_id, "result": {"content": [{"type": "text", "text": json.dumps(res, ensure_ascii=False)}]}}
        if t_name == "mx_memory_add":
            res = mem.add(args.get("text", ""), user_id=args.get("user_id", "default"), doc_name=args.get("doc_name", "MCP_Agent"))
            return {"jsonrpc": "2.0", "id": rpc_id, "result": {"content": [{"type": "text", "text": json.dumps(res, ensure_ascii=False)}]}}
    return {"jsonrpc": "2.0", "id": rpc_id, "error": {"code": -32601, "message": "Метод MCP не найден"}}

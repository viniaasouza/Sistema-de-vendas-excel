import base64
import datetime
import difflib
import io
import json
import logging
import os
import re
import shutil
import time
import unicodedata
from typing import List, Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import requests
from fastapi import FastAPI, Query
from fastapi.responses import PlainTextResponse
from lxml import etree
from pydantic import BaseModel
from pypdf import PdfReader

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
logger = logging.getLogger("vivaben_entradas")

app = FastAPI(title="Vivaben Entradas & Estoque API", version="1.0.0")

GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
if "=" in GEMINI_API_KEY or len(GEMINI_API_KEY) < 20:
    GEMINI_API_KEY = ""
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite").strip() or "gemini-3.5-flash-lite"
GEMINI_FALLBACK_MODELS = [
    m.strip()
    for m in os.getenv(
        "GEMINI_FALLBACK_MODELS",
        "gemini-3.5-flash-lite,gemini-3.1-flash-lite,gemini-3.5-flash,gemini-2.5-flash",
    ).split(",")
    if m.strip()
]
GESTAO_DIR = "/gestao"
NOTAS_DIR = os.path.join(GESTAO_DIR, "Notas_Entrada_Estoque")
SIM_PATH = os.path.join(GESTAO_DIR, "Precificacao_Vivaben", "Simulador_Precificacao_Vivaben.xlsx")
SIM_BACKUP = os.path.join(GESTAO_DIR, "Precificacao_Vivaben", ".backup_simulador_pre_sync.xlsx")

MESES_PT = {
    1: "01_Janeiro", 2: "02_Fevereiro", 3: "03_Marco", 4: "04_Abril",
    5: "05_Maio", 6: "06_Junho", 7: "07_Julho", 8: "08_Agosto",
    9: "09_Setembro", 10: "10_Outubro", 11: "11_Novembro", 12: "12_Dezembro",
}

INSUMO_KEYWORDS = (
    "seringa", "agulha", "microcanula", "canula", "toxina", "botox", "enzima",
    "luva", "algodao", "gaze", "lencol", "creme massagem", "oleo corporal",
    "gel ", "acido", "pdrn", "subskin", "tirzepatida", "adek", "complexo b",
    "coenzima", "q10", "vitamina c", "desoxicolato", "papada", "flacidez",
    "preenchimento", "fill", "lift", "bioestimulador", "mascara pilula", "touca",
    "ampola", "intradermo", "steellight", "dmae", "d-pantenol", "argila"
)

ADMIN_KEYWORDS = (
    "aluguel", "iptu", "honorario", "contab", "adicional anual", "condominio",
    "energia eletrica", "agua e esgoto", "internet", "telefone", "tarifa bancaria",
    "mensalidade", "juros", "multa", "darf", "das "
)


class ParseRequest(BaseModel):
    filename: str
    content_b64: str
    catalog_lines: Optional[str] = ""
    catalog: Optional[List[dict]] = None


class SyncPrecificacaoRequest(BaseModel):
    fornecedor: str = ""
    numero_nota: str = ""
    data_nota: str = ""
    items_lines: Optional[str] = ""
    items: Optional[List[dict]] = None


def strip_accents(s: str) -> str:
    nfkd = unicodedata.normalize("NFKD", str(s or ""))
    return "".join(c for c in nfkd if not unicodedata.combining(c)).lower().strip()


def sanitize_pipe(s: str) -> str:
    return re.sub(r"[\r\n]+", " ", str(s or "")).replace("|", "/").strip()


def safe_filename_part(s: str, fallback: str = "DOC") -> str:
    s_clean = re.sub(r"[^A-Za-z0-9._-]+", "_", strip_accents(s)).strip("_")
    return (s_clean[:32] or fallback)


def parse_catalog(req: ParseRequest) -> List[dict]:
    items = []
    if req.catalog:
        for it in req.catalog:
            items.append({
                "id": int(it.get("id", 0)),
                "tipo": str(it.get("tipo", "")),
                "descricao": str(it.get("descricao", "")),
                "preco_venda": float(it.get("preco_venda", 0) or 0),
            })
    elif req.catalog_lines:
        for line in req.catalog_lines.splitlines():
            parts = line.split("|")
            if len(parts) >= 3 and parts[0].strip().isdigit():
                pv = 0.0
                if len(parts) >= 4:
                    try:
                        pv = float(parts[3].strip().replace(",", "."))
                    except Exception:
                        pv = 0.0
                items.append({
                    "id": int(parts[0].strip()),
                    "tipo": parts[1].strip(),
                    "descricao": parts[2].strip(),
                    "preco_venda": pv,
                })
    return items


def is_despesa_administrativa(desc: str, cat_hint: str = "") -> bool:
    txt = strip_accents(desc + " " + cat_hint)
    if "despesa administrativa" in txt:
        return True
    return any(kw in txt for kw in ADMIN_KEYWORDS)


def is_insumo_clinico(desc: str, cat_hint: str = "") -> bool:
    txt = strip_accents(desc + " " + cat_hint)
    if "insumo" in txt or "injet" in txt or "enzima" in txt or "descart" in txt:
        return True
    return any(kw in txt for kw in INSUMO_KEYWORDS)


def match_catalog_item(desc: str, catalog: List[dict], cat_hint: str = "") -> dict:
    if is_despesa_administrativa(desc, cat_hint):
        return {
            "matched_id": 0,
            "matched_name": "(Despesa Administrativa - Ignorar)",
            "matched_pv": 0.0,
            "score": 0.0,
            "destino": "IGNORAR",
        }

    d_norm = strip_accents(desc)
    d_tokens = set(re.findall(r"[a-z0-9]{2,}", d_norm))
    best = None
    best_score = 0.0
    for cat in catalog:
        c_norm = strip_accents(cat["descricao"])
        c_tokens = set(re.findall(r"[a-z0-9]{2,}", c_norm))
        jaccard = len(d_tokens & c_tokens) / max(1, len(d_tokens | c_tokens))
        seq = difflib.SequenceMatcher(None, d_norm, c_norm).ratio()
        score = 0.65 * jaccard + 0.35 * seq
        if cat["tipo"].lower().startswith("prod"):
            score += 0.05
        if score > best_score:
            best_score = score
            best = cat

    insumo = is_insumo_clinico(desc, cat_hint)
    if best and best_score >= 0.48:
        destino = "PRECIFICACAO" if (insumo or not best["tipo"].lower().startswith("prod")) else "ESTOQUE"
        return {
            "matched_id": best["id"],
            "matched_name": best["descricao"],
            "matched_pv": best["preco_venda"],
            "score": round(best_score, 3),
            "destino": destino,
        }
    return {
        "matched_id": 0,
        "matched_name": "[+ CADASTRAR NOVO PRODUTO]" if not insumo else "(Insumo Clínico / Cabine)",
        "matched_pv": 0.0,
        "score": round(best_score, 3),
        "destino": "PRECIFICACAO" if insumo else "ESTOQUE",
    }


def archive_file(raw_bytes: bytes, orig_filename: str, fornecedor: str, num_nota: str, data_emissao: str) -> tuple:
    now = datetime.datetime.now()
    dt_use = now
    m = re.match(r"(\d{2})/(\d{2})/(\d{4})", str(data_emissao or ""))
    if m:
        try:
            dt_use = datetime.datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except Exception:
            dt_use = now

    yr_dir = str(dt_use.year)
    mo_dir = MESES_PT.get(dt_use.month, f"{dt_use.month:02d}")
    target_dir = os.path.join(NOTAS_DIR, yr_dir, mo_dir)
    os.makedirs(target_dir, exist_ok=True)

    ext = os.path.splitext(orig_filename)[1].lower() or ".bin"
    forn_part = safe_filename_part(fornecedor, "Fornecedor")
    nf_part = safe_filename_part(num_nota, "SN")
    stem = f"{dt_use.strftime('%Y-%m-%d')}_{forn_part}_NF{nf_part}"
    candidate = os.path.join(target_dir, stem + ext)
    idx = 2
    while os.path.exists(candidate):
        candidate = os.path.join(target_dir, f"{stem}_{idx}{ext}")
        idx += 1

    with open(candidate, "wb") as f:
        f.write(raw_bytes)

    rel = os.path.relpath(candidate, GESTAO_DIR).replace("/", "\\")
    unc = rf"\\192.168.0.10\Gestao\{rel}"
    return candidate, unc


def parse_nfe_xml(raw_bytes: bytes) -> dict:
    root = etree.fromstring(raw_bytes)

    def find_txt(node, local_path: str, default: str = "") -> str:
        cur = node
        for tag in local_path.split("/"):
            found = cur.find(f".//{{*}}{tag}") if cur is not None else None
            if found is None:
                return default
            cur = found
        return (cur.text or "").strip() if cur is not None else default

    inf = root.find(".//{*}infNFe")
    if inf is None:
        raise ValueError("XML não contém tag <infNFe> válida de NF-e/NFC-e.")

    chave = re.sub(r"\D", "", inf.attrib.get("Id", ""))
    fornecedor = find_txt(inf, "emit/xNome") or find_txt(inf, "emit/xFant") or "Fornecedor XML"
    cnpj = find_txt(inf, "emit/CNPJ")
    num_nf = find_txt(inf, "ide/nNF")
    dh_emi = find_txt(inf, "ide/dhEmi") or find_txt(inf, "ide/dEmi")
    data_emissao = datetime.datetime.now().strftime("%d/%m/%Y")
    m_dt = re.match(r"(\d{4})-(\d{2})-(\d{2})", dh_emi)
    if m_dt:
        data_emissao = f"{m_dt.group(3)}/{m_dt.group(2)}/{m_dt.group(1)}"

    v_nf = float(find_txt(inf, "total/ICMSTot/vNF", "0") or 0)
    v_frete = float(find_txt(inf, "total/ICMSTot/vFrete", "0") or 0)
    v_desc = float(find_txt(inf, "total/ICMSTot/vDesc", "0") or 0)
    v_prod_tot = float(find_txt(inf, "total/ICMSTot/vProd", "0") or 0)

    tpag_map = {
        "01": "Dinheiro", "03": "Cartão de Crédito", "04": "Cartão de Débito",
        "15": "Boleto", "17": "PIX", "20": "PIX",
    }
    tpag = find_txt(inf, "pag/detPag/tPag", "17")
    forma_pgto = tpag_map.get(tpag, "PIX")
    dups = inf.findall(".//{*}cobr/{*}dup")
    parcelas = max(1, len(dups))

    itens = []
    dets = inf.findall(".//{*}det")
    for det in dets:
        prod = det.find(".//{*}prod")
        if prod is None:
            continue
        desc = find_txt(prod, "xProd", "Item sem descrição")
        qtd = float(find_txt(prod, "qCom", "1") or 1)
        v_prod = float(find_txt(prod, "vProd", "0") or 0)
        # Prorate freight & discount proportionally across items if invoice totals differ from vProd
        ratio = (v_prod / v_prod_tot) if v_prod_tot > 0 else (1.0 / max(1, len(dets)))
        adj_tot = round(v_prod + (v_frete - v_desc) * ratio, 2)
        custo_unit = round(adj_tot / qtd, 2) if qtd > 0 else adj_tot
        itens.append({
            "descricao": desc,
            "quantidade": round(qtd, 3),
            "custo_unitario": custo_unit,
            "valor_total": adj_tot,
            "categoria": "Home Care" if not is_insumo_clinico(desc) else "Insumo Clínico",
        })

    if v_nf <= 0:
        v_nf = round(sum(i["valor_total"] for i in itens), 2)

    return {
        "source": "xml_local",
        "needs_api_key": False,
        "fornecedor": fornecedor,
        "cnpj": cnpj,
        "numero_nota": num_nf,
        "data_emissao": data_emissao,
        "chave_nfe": chave,
        "valor_total": round(v_nf, 2),
        "forma_pagamento": forma_pgto,
        "parcelas": parcelas,
        "itens": itens,
    }


def _to_float(val, default: float = 0.0) -> float:
    if val is None or isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s:
        return default
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return default


def _to_int(val, default: int = 1) -> int:
    try:
        v = int(round(_to_float(val, float(default))))
        return v if v > 0 else default
    except Exception:
        return default


def _extract_json_dict(raw_txt: str) -> dict:
    txt = str(raw_txt or "").strip()
    if txt.startswith("```"):
        txt = re.sub(r"^```(?:json)?\s*", "", txt, flags=re.I)
        txt = re.sub(r"\s*```$", "", txt).strip()
    parsed = json.loads(txt)
    if isinstance(parsed, list):
        for elem in parsed:
            if isinstance(elem, dict):
                return elem
        raise ValueError("Resposta JSON em lista sem objeto válido.")
    if not isinstance(parsed, dict):
        raise ValueError(f"Tipo JSON inesperado: {type(parsed).__name__}")
    return parsed


def call_gemini_extract(raw_bytes: bytes, mime_type: str, text_hint: str = "") -> dict:
    prompt = (
        "Você é um assistente fiscal de uma clínica de estética brasileira (Clínica Vivaben). "
        "Extraia os dados desta nota fiscal, pedido, boleto ou orçamento de fornecedor e retorne APENAS JSON válido no esquema:\n"
        '{"fornecedor": string, "cnpj": string, "numero_nota": string, "data_emissao": "DD/MM/YYYY", '
        '"chave_nfe": string, "valor_total": number, "forma_pagamento": "PIX|Cartão de Crédito|Cartão de Débito|Boleto|Dinheiro", '
        '"parcelas": integer, "itens": [{"descricao": string, "quantidade": number, "custo_unitario": number, '
        '"valor_total": number, "categoria": "Home Care|Injetável|Enzima / Ativo|Descartável / Insumo|Despesa Administrativa"}]}.\n'
        "Regras: ignore itens riscados à caneta; se houver desconto global ou frete, aplique proporcionalmente ou mantenha o valor pago real; "
        "em boletos bancários de carnê (ex.: aluguel, condomínio, contabilidade), use a DATA DE VENCIMENTO do boleto em data_emissao "
        "(e não a data antiga de emissão do carnê). Para aluguel, IPTU, honorários contábeis, energia, água, internet ou impostos, "
        "use categoria 'Despesa Administrativa'. Use números decimais com ponto e strings limpas em português."
    )
    parts = [{"text": prompt}]
    if text_hint:
        parts.append({"text": f"Texto extraído do PDF:\n{text_hint[:15000]}"})
    else:
        parts.append({
            "inlineData": {
                "mimeType": mime_type,
                "data": base64.b64encode(raw_bytes).decode("ascii"),
            }
        })

    models = [GEMINI_MODEL] + [m for m in GEMINI_FALLBACK_MODELS if m != GEMINI_MODEL]
    last_err = "Falha desconhecida ao chamar Gemini"

    for idx, model in enumerate(models):
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={GEMINI_API_KEY}"
        max_attempts = 2 if idx == 0 else 1

        for attempt in range(1, max_attempts + 1):
            t0 = time.time()
            gen_cfg = {"responseMimeType": "application/json", "temperature": 0.1}
            if "2.5" in model:
                gen_cfg["thinkingConfig"] = {"thinkingBudget": 0}
            else:
                gen_cfg["thinkingConfig"] = {"thinkingLevel": "MINIMAL"}

            payload = {
                "contents": [{"role": "user", "parts": parts}],
                "generationConfig": gen_cfg,
            }

            try:
                resp = requests.post(url, json=payload, timeout=22)
                elapsed = time.time() - t0

                if resp.status_code == 400 and ("thinkingConfig" in resp.text or "thinking" in resp.text.lower()):
                    logger.warning("Gemini model=%s rejected thinkingConfig; retrying without it", model)
                    gen_cfg_plain = {"responseMimeType": "application/json", "temperature": 0.1}
                    payload_plain = {"contents": [{"role": "user", "parts": parts}], "generationConfig": gen_cfg_plain}
                    resp = requests.post(url, json=payload_plain, timeout=22)
                    elapsed = time.time() - t0

                if resp.status_code in (429, 500, 502, 503, 504):
                    reason = "alta demanda" if resp.status_code == 503 else f"status {resp.status_code}"
                    last_err = f"HTTP {resp.status_code} - {reason} ({model})"
                    logger.warning("Gemini model=%s attempt=%d failed (%s) in %.2fs", model, attempt, last_err, elapsed)
                    if attempt < max_attempts:
                        time.sleep(1.5)
                    continue

                if resp.status_code != 200:
                    last_err = f"HTTP {resp.status_code} ({model})"
                    logger.warning("Gemini model=%s attempt=%d failed (%s) in %.2fs: %s", model, attempt, last_err, elapsed, resp.text[:200])
                    break

                data = resp.json()
                cands = data.get("candidates") or []
                if not cands:
                    last_err = f"Sem candidates na resposta ({model})"
                    logger.warning("Gemini model=%s attempt=%d returned no candidates", model, attempt)
                    continue

                resp_parts = (cands[0].get("content") or {}).get("parts") or []
                raw_txt = "".join(
                    p.get("text", "")
                    for p in resp_parts
                    if not p.get("thought") and isinstance(p.get("text"), str)
                )
                parsed = _extract_json_dict(raw_txt)
                parsed["source"] = f"gemini_{model}"
                parsed["needs_api_key"] = False
                logger.info(
                    "Gemini OK model=%s elapsed=%.2fs fornecedor=%s itens=%d",
                    model,
                    elapsed,
                    str(parsed.get("fornecedor", ""))[:40],
                    len(parsed.get("itens") or []),
                )
                return parsed
            except requests.RequestException as e:
                elapsed = time.time() - t0
                last_err = f"{type(e).__name__} ({model})"
                logger.warning("Gemini model=%s attempt=%d failed (%s) in %.2fs", model, attempt, last_err, elapsed)
                if attempt < max_attempts:
                    time.sleep(1.5)
            except Exception as e:
                elapsed = time.time() - t0
                last_err = f"{type(e).__name__}: {str(e)[:80]} ({model})"
                logger.warning("Gemini model=%s attempt=%d parse failed (%s) in %.2fs", model, attempt, last_err, elapsed)
                if attempt < max_attempts:
                    time.sleep(1.5)

    raise RuntimeError(last_err)


def parse_pdf_local(raw_bytes: bytes) -> tuple:
    reader = PdfReader(io.BytesIO(raw_bytes))
    txt = "\n".join((p.extract_text() or "") for p in reader.pages).strip()
    if GEMINI_API_KEY and (len(txt) > 20 or len(raw_bytes) < 5_000_000):
        try:
            if len(txt) > 80:
                return call_gemini_extract(raw_bytes, "application/pdf", text_hint=txt), txt
            return call_gemini_extract(raw_bytes, "application/pdf"), txt
        except Exception as e:
            logger.warning("PDF Gemini fallback to local regex: %s", e)

    if len(txt) < 30:
        return {
            "source": "pdf_scanned",
            "needs_api_key": True,
            "fornecedor": "PDF Digitalizado",
            "cnpj": "",
            "numero_nota": "",
            "data_emissao": datetime.datetime.now().strftime("%d/%m/%Y"),
            "chave_nfe": "",
            "valor_total": 0.0,
            "forma_pagamento": "PIX",
            "parcelas": 1,
            "itens": [],
        }, txt

    # Regex fallback for text-based Brazilian DANFE/PDFs
    m_date = re.search(r"(\d{2}/\d{2}/20\d{2})", txt)
    m_nf = re.search(r"(?:N[ºo°.]*\s*|NF-?e\s*N[ºo°.]*\s*)(\d{3,9})", txt, re.I)
    m_chave = re.search(r"(\d{4}\s*\d{4}\s*\d{4}\s*\d{4}\s*\d{4}\s*\d{4}\s*\d{4}\s*\d{4}\s*\d{4}\s*\d{4}\s*\d{4})", txt)
    m_tot = re.search(r"VALOR TOTAL DA NOTA[^\d]*([\d.]+,\d{2})", txt, re.I)
    if not m_tot:
        nums = re.findall(r"(\d{1,3}(?:\.\d{3})*,\d{2})", txt)
        vals = [float(n.replace(".", "").replace(",", ".")) for n in nums] if nums else [0.0]
        tot_val = max(vals)
    else:
        tot_val = float(m_tot.group(1).replace(".", "").replace(",", "."))

    lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
    fornecedor = "Fornecedor PDF"
    for ln in lines[:12]:
        if any(k in ln.upper() for k in ("LTDA", "EIRELI", "COSMETIC", "HOSPITALAR", "ESTETICA", "DISTRIBUIDORA")):
            fornecedor = ln[:60]
            break

    return {
        "source": "pdf_local_text",
        "needs_api_key": not bool(GEMINI_API_KEY),
        "fornecedor": fornecedor,
        "cnpj": "",
        "numero_nota": m_nf.group(1) if m_nf else "",
        "data_emissao": m_date.group(1) if m_date else datetime.datetime.now().strftime("%d/%m/%Y"),
        "chave_nfe": re.sub(r"\D", "", m_chave.group(1)) if m_chave else "",
        "valor_total": round(tot_val, 2),
        "forma_pagamento": "PIX",
        "parcelas": 1,
        "itens": [],
    }, txt


@app.get("/health")
def health():
    return {
        "status": "ok",
        "gemini_configured": bool(GEMINI_API_KEY),
        "model": GEMINI_MODEL,
        "fallback_models": GEMINI_FALLBACK_MODELS,
        "gestao_mounted": os.path.isdir(GESTAO_DIR),
    }


@app.post("/parse-invoice")
def parse_invoice(req: ParseRequest, format: str = Query(default="json"), dry_run: bool = Query(default=False)):
    raw_bytes = base64.b64decode(req.content_b64)
    ext = os.path.splitext(req.filename)[1].lower()
    catalog = parse_catalog(req)

    if ext == ".xml":
        parsed = parse_nfe_xml(raw_bytes)
        msg = f"XML NF-e lido localmente com sucesso ({len(parsed['itens'])} itens)."
    elif ext == ".pdf":
        parsed, _ = parse_pdf_local(raw_bytes)
        if parsed["itens"]:
            msg = f"PDF lido com sucesso ({len(parsed['itens'])} itens)."
        elif parsed["needs_api_key"]:
            msg = "PDF arquivado! Para ler itens automaticamente de PDF escaneado, configure GEMINI_API_KEY no servidor — ou adicione os itens manualmente abaixo."
        else:
            msg = "Cabeçalho do PDF extraído! Confira/adicione os itens abaixo."
    elif ext in (".jpg", ".jpeg", ".png", ".webp"):
        mime = "image/png" if ext == ".png" else ("image/webp" if ext == ".webp" else "image/jpeg")
        if GEMINI_API_KEY:
            try:
                parsed = call_gemini_extract(raw_bytes, mime)
                msg = f"Foto lida via Gemini Vision ({len(parsed.get('itens') or [])} itens extraídos)."
            except Exception as e:
                logger.error("Gemini image parse failed for %s: %s", req.filename, e)
                parsed = {
                    "source": "image_gemini_error",
                    "needs_api_key": False,
                    "fornecedor": "Fornecedor (Conferir)",
                    "cnpj": "",
                    "numero_nota": "",
                    "data_emissao": datetime.datetime.now().strftime("%d/%m/%Y"),
                    "chave_nfe": "",
                    "valor_total": 0.0,
                    "forma_pagamento": "PIX",
                    "parcelas": 1,
                    "itens": [],
                }
                msg = f"Foto arquivada! Erro ao chamar Gemini ({str(e)[:120]}) — lance os itens abaixo."
        else:
            parsed = {
                "source": "image_no_key",
                "needs_api_key": True,
                "fornecedor": "Nota em Foto",
                "cnpj": "",
                "numero_nota": "",
                "data_emissao": datetime.datetime.now().strftime("%d/%m/%Y"),
                "chave_nfe": "",
                "valor_total": 0.0,
                "forma_pagamento": "PIX",
                "parcelas": 1,
                "itens": [],
            }
            msg = "Foto arquivada! Para leitura automática de fotos, configure sua GEMINI_API_KEY no servidor (ou adicione os itens manualmente abaixo)."
    else:
        err_p = f"ERR|Extensão não suportada: {ext}"
        if format == "vba":
            return PlainTextResponse(err_p, media_type="text/plain; charset=utf-8")
        return {"ok": False, "error": f"Extensão não suportada: {ext}", "vba_payload": err_p}

    # Match each item against catalog
    enriched_items = []
    for it in (parsed.get("itens") or []):
        desc = str(it.get("descricao") or "").strip()
        qtd = _to_float(it.get("quantidade"), 1.0)
        if qtd <= 0:
            qtd = 1.0
        cu = _to_float(it.get("custo_unitario"), 0.0)
        tot = _to_float(it.get("valor_total"), round(qtd * cu, 2))
        if cu <= 0 and tot > 0 and qtd > 0:
            cu = round(tot / qtd, 2)
        cat_hint = str(it.get("categoria") or "")
        m = match_catalog_item(desc, catalog, cat_hint)
        enriched_items.append({
            "descricao": desc,
            "quantidade": round(qtd, 3),
            "custo_unitario": round(cu, 2),
            "valor_total": round(tot, 2),
            "categoria": cat_hint or ("Insumo Clínico" if m["destino"] == "PRECIFICACAO" else "Home Care"),
            **m,
        })

    if dry_run:
        unc_path = "(dry-run)"
    else:
        _, unc_path = archive_file(
            raw_bytes,
            req.filename,
            parsed.get("fornecedor") or "Fornecedor",
            parsed.get("numero_nota") or "SN",
            parsed.get("data_emissao") or "",
        )

    v_tot = _to_float(parsed.get("valor_total"), 0.0)
    n_parc = _to_int(parsed.get("parcelas"), 1)

    lines = [
        "|".join([
            "HEADER",
            "1" if parsed.get("needs_api_key") else "0",
            sanitize_pipe(parsed.get("source") or ""),
            sanitize_pipe(parsed.get("fornecedor") or ""),
            sanitize_pipe(parsed.get("cnpj") or ""),
            sanitize_pipe(parsed.get("numero_nota") or ""),
            sanitize_pipe(parsed.get("data_emissao") or ""),
            sanitize_pipe(parsed.get("chave_nfe") or ""),
            f"{v_tot:.2f}",
            sanitize_pipe(parsed.get("forma_pagamento") or "PIX"),
            str(n_parc),
            sanitize_pipe(unc_path),
            sanitize_pipe(msg),
        ])
    ]
    for it in enriched_items:
        lines.append("|".join([
            "ITEM",
            it["destino"],
            str(it["matched_id"]),
            sanitize_pipe(it["matched_name"]),
            f"{it['matched_pv']:.2f}",
            sanitize_pipe(it["descricao"]),
            f"{it['quantidade']:.3f}".rstrip("0").rstrip(".") or "1",
            f"{it['custo_unitario']:.2f}",
            f"{it['valor_total']:.2f}",
            sanitize_pipe(it["categoria"]),
        ]))

    vba_str = "\n".join(lines)
    if format == "vba":
        return PlainTextResponse(vba_str, media_type="text/plain; charset=utf-8")
    return {
        "ok": True,
        "source": parsed.get("source"),
        "needs_api_key": bool(parsed.get("needs_api_key")),
        "fornecedor": parsed.get("fornecedor") or "",
        "numero_nota": parsed.get("numero_nota") or "",
        "data_emissao": parsed.get("data_emissao") or "",
        "chave_nfe": parsed.get("chave_nfe") or "",
        "valor_total": v_tot,
        "forma_pagamento": parsed.get("forma_pagamento") or "PIX",
        "parcelas": n_parc,
        "archived_unc": unc_path,
        "mensagem": msg,
        "itens": enriched_items,
        "vba_payload": vba_str,
    }


@app.post("/sync-precificacao")
def sync_precificacao(req: SyncPrecificacaoRequest, format: str = Query(default="json")):
    if not os.path.exists(SIM_PATH):
        msg = f"Planilha de precificação não encontrada: {SIM_PATH}"
        if format == "vba":
            return PlainTextResponse(f"ERR|{msg}", media_type="text/plain; charset=utf-8")
        return {"ok": False, "error": msg, "vba_payload": f"ERR|{msg}"}

    items = []
    if req.items:
        items = req.items
    elif req.items_lines:
        for line in req.items_lines.splitlines():
            parts = line.split("|")
            if len(parts) >= 5:
                try:
                    items.append({
                        "categoria": parts[0].strip(),
                        "descricao": parts[1].strip(),
                        "quantidade": float(parts[2].strip().replace(",", ".")),
                        "custo_unitario": float(parts[3].strip().replace(",", ".")),
                        "preco_venda": float(parts[4].strip().replace(",", ".")) if parts[4].strip() else 0.0,
                        "obs": parts[5].strip() if len(parts) > 5 else "",
                    })
                except Exception:
                    continue

    if not items:
        if format == "vba":
            return PlainTextResponse("OK|0|0", media_type="text/plain; charset=utf-8")
        return {"ok": True, "added": 0, "vba_payload": "OK|0|0"}

    try:
        shutil.copy2(SIM_PATH, SIM_BACKUP)
        wb = openpyxl.load_workbook(SIM_PATH)
        ws = wb["CUSTOS_REAIS_NOTAS"]
        forn_lbl = f"{req.fornecedor} NF {req.numero_nota}".strip() if req.numero_nota else (req.fornecedor or "Entrada Sistema")
        dt_lbl = req.data_nota or datetime.datetime.now().strftime("%d/%m/%Y")

        fill_zebra = PatternFill("solid", fgColor="F7FAFB")
        fill_white = PatternFill("solid", fgColor="FFFFFF")
        fill_calc = PatternFill("solid", fgColor="EDF4F6")
        thin = Side(border_style="thin", color="CFD8DC")
        b_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
        f_norm = Font(name="Calibri", size=10, color="1F2933")
        f_bold = Font(name="Calibri", size=10, bold=True, color="1F2933")
        fmt_brl = "R$ #,##0.00"
        fmt_pct = "0.0%"

        r = ws.max_row + 1
        added = 0
        for it in items:
            cu = float(it.get("custo_unitario", 0) or 0)
            qtd = float(it.get("quantidade", 1) or 1)
            pv = float(it.get("preco_venda", 0) or 0)
            pv_val = pv if pv > 0 else None
            idx = r - 4
            fill = fill_white if idx % 2 == 0 else fill_zebra
            ws.row_dimensions[r].height = 22
            vals = [
                it.get("categoria") or "Home Care",
                forn_lbl[:28],
                dt_lbl[:12],
                str(it.get("descricao", ""))[:70],
                qtd,
                cu,
                pv_val,
                f'=IF(AND(G{r}>0,F{r}>0),(G{r}-F{r})/G{r},"-")',
                it.get("obs") or "Importado automaticamente via Entrada de Nota",
            ]
            for c, v in enumerate(vals, 1):
                cell = ws.cell(r, c, v)
                cell.border = b_cell
                cell.font = f_bold if c in (6, 8) else f_norm
                cell.fill = fill_calc if c == 8 else fill
                if c in (3, 5):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif c in (6, 7):
                    cell.number_format = fmt_brl
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif c == 8:
                    cell.number_format = fmt_pct
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(vertical="center", wrap_text=True)
            r += 1
            added += 1

        tmp_path = SIM_PATH + ".tmp"
        wb.save(tmp_path)
        os.replace(tmp_path, SIM_PATH)
        total_items = ws.max_row - 3
        vba_out = f"OK|{added}|{total_items}"
        if format == "vba":
            return PlainTextResponse(vba_out, media_type="text/plain; charset=utf-8")
        return {"ok": True, "added": added, "total_items": total_items, "vba_payload": vba_out}
    except PermissionError:
        msg = "Planilha Simulador_Precificacao_Vivaben.xlsx está aberta/travada em outro computador. Feche-a para sincronizar."
        if format == "vba":
            return PlainTextResponse(f"ERR|{msg}", media_type="text/plain; charset=utf-8")
        return {"ok": False, "error": msg, "vba_payload": f"ERR|{msg}"}
    except Exception as e:
        if format == "vba":
            return PlainTextResponse(f"ERR|{e}", media_type="text/plain; charset=utf-8")
        return {"ok": False, "error": str(e), "vba_payload": f"ERR|{e}"}

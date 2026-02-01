"""
Timesheet Processor - Enhanced FastAPI Version with Rich AI Analysis

Key Features:
1. Rich narrative transformation (not just abbreviation expansion)
2. Work phase classification (UTBMS codes)
3. AI-generated executive summary with insights
4. Value articulation for client
5. Detailed issue analysis
"""

from fastapi import FastAPI, BackgroundTasks, HTTPException
from pydantic import BaseModel
from typing import Optional, Dict, List
import asyncio
import aiohttp
import json
import os
import io
import hashlib
import logging
from datetime import datetime, timezone
from collections import defaultdict

# Azure Storage
from azure.storage.blob import BlobServiceClient

# Pandas & Excel
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# Logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Create app
app = FastAPI(
    title="Timesheet Narrative Processor",
    description="AI-powered legal billing narrative enhancement with UTBMS classification",
    version="2.0.0"
)

# ============================================
# CONFIGURATION
# ============================================

STORAGE_CONN = os.environ.get("AZURE_STORAGE_CONNECTION_STRING") or os.environ.get("AzureWebJobsStorage")
IN_CONTAINER = "timesheets-in"
OUT_CONTAINER = "timesheets-out"
JOBS_CONTAINER = "timesheets-jobs"

BATCH_SIZE = 30  # Smaller batches for richer responses
MAX_CONCURRENT = 8
API_TIMEOUT = 120  # Longer timeout for detailed analysis


# ============================================
# MODELS
# ============================================

class ProcessRequest(BaseModel):
    blob_name: str
    client_id: str = "default"


# ============================================
# CLIENT PROFILES (Enhanced)
# ============================================

CLIENT_PROFILES = {
    "default": {
        "client_name": "Standard UK Law Firm",
        "max_narrative_words": 50,
        "formality_level": "formal",
        "prohibited_terms": ["misc", "various", "admin", "general", "sundry", "etc"],
        "requires_task_detail": True,
        "block_billing_allowed": False,
        "minimum_time_increment": 0.1,
        "narrative_style": "professional_detailed",
        "value_articulation": True,
    },
    "shell_global": {
        "client_name": "Shell Global Legal",
        "max_narrative_words": 35,
        "formality_level": "concise",
        "prohibited_terms": ["regarding", "concerning", "misc", "various", "in relation to"],
        "requires_task_detail": True,
        "block_billing_allowed": False,
        "minimum_time_increment": 0.1,
        "narrative_style": "concise_action_focused",
        "value_articulation": True,
        "preferred_verbs": ["Reviewed", "Analysed", "Drafted", "Advised", "Negotiated", "Prepared"],
    },
    "barclays_legal": {
        "client_name": "Barclays Legal Panel",
        "max_narrative_words": 45,
        "formality_level": "formal",
        "prohibited_terms": ["misc", "various", "admin", "etc", "re:", "re "],
        "requires_task_detail": True,
        "block_billing_allowed": False,
        "minimum_time_increment": 0.1,
        "narrative_style": "formal_banking",
        "value_articulation": True,
        "requires_regulatory_context": True,
    },
    "government_gld": {
        "client_name": "Government Legal Department",
        "max_narrative_words": 60,
        "formality_level": "formal",
        "prohibited_terms": ["misc", "various", "admin", "sundry"],
        "requires_task_detail": True,
        "block_billing_allowed": False,
        "minimum_time_increment": 0.1,
        "narrative_style": "formal_government",
        "value_articulation": True,
        "requires_public_interest_context": True,
    },
    "hsbc": {
        "client_name": "HSBC Holdings plc",
        "max_narrative_words": 45,
        "formality_level": "standard",
        "prohibited_terms": ["misc", "various", "admin"],
        "requires_task_detail": True,
        "block_billing_allowed": False,
        "minimum_time_increment": 0.1,
        "narrative_style": "professional_banking",
        "value_articulation": True,
    },
    "bp_legal": {
        "client_name": "BP Legal Services",
        "max_narrative_words": 40,
        "formality_level": "standard",
        "prohibited_terms": ["misc", "general work"],
        "requires_task_detail": True,
        "block_billing_allowed": True,
        "minimum_time_increment": 0.25,
        "narrative_style": "energy_sector",
        "value_articulation": True,
    },
}


# ============================================
# STORAGE HELPERS
# ============================================

def get_blob_service():
    if not STORAGE_CONN:
        raise ValueError("AZURE_STORAGE_CONNECTION_STRING not set")
    return BlobServiceClient.from_connection_string(STORAGE_CONN)


def ensure_container(name: str):
    try:
        get_blob_service().create_container(name)
    except:
        pass


def read_blob(container: str, blob_name: str) -> bytes:
    bs = get_blob_service()
    bc = bs.get_blob_client(container, blob_name)
    return bc.download_blob().readall()


def write_blob(container: str, blob_name: str, data: bytes, content_type: str = None):
    ensure_container(container)
    bs = get_blob_service()
    bc = bs.get_blob_client(container, blob_name)
    bc.upload_blob(data, overwrite=True, content_type=content_type)


def save_job(job_id: str, data: dict):
    write_blob(JOBS_CONTAINER, f"{job_id}.json", json.dumps(data).encode(), "application/json")


def load_job(job_id: str) -> Optional[dict]:
    try:
        return json.loads(read_blob(JOBS_CONTAINER, f"{job_id}.json"))
    except:
        return None


# ============================================
# ENDPOINTS
# ============================================

@app.get("/")
async def root():
    return {
        "message": "Timesheet Narrative Processor API - Enhanced Version",
        "version": "2.0.0",
        "features": [
            "AI-powered narrative enhancement",
            "Work phase classification (UTBMS)",
            "Executive summary with insights",
            "Issue detection and recommendations",
            "Client-specific billing guidelines"
        ],
        "docs": "/docs"
    }


@app.get("/health")
async def health():
    return {
        "status": "healthy",
        "version": "2.0.0-enhanced",
        "storage": STORAGE_CONN is not None,
        "clients": list(CLIENT_PROFILES.keys()),
        "features": {
            "narrative_enhancement": True,
            "phase_classification": True,
            "executive_summary": True,
            "issue_detection": True
        }
    }


@app.get("/clients")
async def clients():
    return {
        "clients": [
            {
                "id": k,
                "name": v["client_name"],
                "style": v.get("narrative_style", "standard"),
                "max_words": v["max_narrative_words"],
                "block_billing": v.get("block_billing_allowed", False)
            }
            for k, v in CLIENT_PROFILES.items()
        ]
    }


@app.post("/process", status_code=202)
async def process(request: ProcessRequest, background_tasks: BackgroundTasks):
    """Start async processing with enhanced AI analysis"""
    blob_name = request.blob_name
    client_id = request.client_id if request.client_id in CLIENT_PROFILES else "default"
    
    # Verify file exists
    try:
        bs = get_blob_service()
        bc = bs.get_blob_client(IN_CONTAINER, blob_name)
        props = bc.get_blob_properties()
        file_size = props.size
    except:
        raise HTTPException(404, f"File not found: {blob_name}")
    
    # Create job
    job_id = hashlib.md5(f"{blob_name}:{datetime.now(timezone.utc).isoformat()}".encode()).hexdigest()[:12]
    
    save_job(job_id, {
        "job_id": job_id,
        "status": "queued",
        "blob_name": blob_name,
        "client_id": client_id,
        "file_size_bytes": file_size,
        "created_at": datetime.now(timezone.utc).isoformat()
    })
    
    # Start background task
    background_tasks.add_task(process_job, job_id, blob_name, client_id)
    
    return {
        "job_id": job_id,
        "status": "queued",
        "client_id": client_id,
        "client_name": CLIENT_PROFILES[client_id]["client_name"],
        "status_url": f"/status/{job_id}"
    }


@app.get("/status/{job_id}")
async def status(job_id: str):
    """Check job status"""
    job = load_job(job_id)
    if not job:
        raise HTTPException(404, f"Job not found: {job_id}")
    return job


# ============================================
# BACKGROUND PROCESSING
# ============================================

async def process_job(job_id: str, blob_name: str, client_id: str):
    """Process timesheet with enhanced AI analysis"""
    start = datetime.now(timezone.utc)
    logger.info(f"=== PROCESSING {job_id}: {blob_name} ===")
    
    try:
        save_job(job_id, {
            "job_id": job_id,
            "status": "running",
            "progress": "Reading file...",
            "blob_name": blob_name,
            "client_id": client_id,
            "started_at": start.isoformat()
        })
        
        # Read & parse
        file_bytes = read_blob(IN_CONTAINER, blob_name)
        entries = parse_file(file_bytes, blob_name)
        logger.info(f"Parsed {len(entries)} entries")
        
        save_job(job_id, {
            "job_id": job_id,
            "status": "running",
            "progress": f"Processing {len(entries)} entries with AI...",
            "blob_name": blob_name,
            "client_id": client_id,
            "total_entries": len(entries),
            "started_at": start.isoformat()
        })
        
        # Process entries
        api_key = os.environ.get("AZURE_OPENAI_API_KEY")
        api_endpoint = os.environ.get("AZURE_OPENAI_ENDPOINT")
        
        if not api_key or not api_endpoint:
            raise ValueError("Missing AZURE_OPENAI_API_KEY or AZURE_OPENAI_ENDPOINT")
        
        result = await process_entries(entries, client_id, api_endpoint, api_key, job_id)
        
        # Generate executive summary
        save_job(job_id, {
            "job_id": job_id,
            "status": "running",
            "progress": "Generating executive summary...",
            "blob_name": blob_name,
            "client_id": client_id,
            "started_at": start.isoformat()
        })
        
        executive_summary = await generate_executive_summary(
            result, client_id, api_endpoint, api_key
        )
        result["executive_summary"] = executive_summary
        
        # Create output
        end = datetime.now(timezone.utc)
        processing_time = (end - start).total_seconds()
        
        excel = create_enhanced_excel(result, {
            "original_filename": blob_name,
            "client_name": CLIENT_PROFILES[client_id]["client_name"],
            "client_id": client_id,
            "processing_time": f"{processing_time:.1f}s",
            "processed_at": end.isoformat()
        })
        
        output_blob = blob_name.rsplit(".", 1)[0] + "_processed.xlsx"
        write_blob(OUT_CONTAINER, output_blob, excel, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        
        # Get summary preview
        summary_text = executive_summary.get("summary", "")
        summary_preview = summary_text[:500] + "..." if len(summary_text) > 500 else summary_text
        
        save_job(job_id, {
            "job_id": job_id,
            "status": "completed",
            "blob_name": blob_name,
            "client_id": client_id,
            "output_blob": output_blob,
            "output_container": OUT_CONTAINER,
            "stats": result.get("stats", {}),
            "executive_summary_preview": summary_preview,
            "processing_time_seconds": round(processing_time, 1),
            "completed_at": end.isoformat()
        })
        
        logger.info(f"=== COMPLETED {job_id} in {processing_time:.1f}s ===")
        
    except Exception as e:
        logger.error(f"Job {job_id} failed: {e}")
        import traceback
        logger.error(traceback.format_exc())
        save_job(job_id, {
            "job_id": job_id,
            "status": "failed",
            "blob_name": blob_name,
            "error": str(e)
        })


# ============================================
# FILE PARSING
# ============================================

def parse_file(file_bytes: bytes, filename: str) -> List[Dict]:
    if filename.lower().endswith(".csv"):
        df = pd.read_csv(io.BytesIO(file_bytes))
    else:
        df = pd.read_excel(io.BytesIO(file_bytes))
    
    col_map = {
        "entry id": "entry_id", "id": "entry_id", "date": "date",
        "time (hrs)": "hours", "hours": "hours", "time": "hours",
        "raw narrative": "narrative", "narrative": "narrative", "description": "narrative",
        "fee earner": "fee_earner", "lawyer": "fee_earner", "timekeeper": "fee_earner",
        "matter code": "matter_code", "matter": "matter_code",
        "matter type": "matter_type", "matter_type": "matter_type", "work type": "matter_type",
        "task type": "task_type", "activity": "task_type", "task code": "task_code",
    }
    df.columns = [col_map.get(c.lower().strip(), c.lower().strip()) for c in df.columns]
    
    entries = []
    for idx, row in df.iterrows():
        entries.append({
            "entry_id": str(row.get("entry_id", f"TS{idx+1:05d}")),
            "date": str(row.get("date", "")),
            "hours": float(row.get("hours", 0)) if pd.notna(row.get("hours")) else 0,
            "narrative": str(row.get("narrative", "")) if pd.notna(row.get("narrative")) else "",
            "fee_earner": str(row.get("fee_earner", "")) if pd.notna(row.get("fee_earner")) else "",
            "matter_code": str(row.get("matter_code", "")) if pd.notna(row.get("matter_code")) else "",
            "matter_type": str(row.get("matter_type", "General Legal Work")) if pd.notna(row.get("matter_type")) else "General Legal Work",
            "task_type": str(row.get("task_type", "")) if pd.notna(row.get("task_type")) else "",
        })
    return entries


# ============================================
# ENHANCED PROMPT
# ============================================

def build_enhanced_prompt(client_id: str) -> str:
    profile = CLIENT_PROFILES.get(client_id, CLIENT_PROFILES["default"])
    
    return f"""You are a legal billing specialist. Your job is to transform brief timesheet narratives into professional billing entries using the MATTER CONTEXT provided.

## CLIENT: {profile['client_name']}
- Maximum words: {profile['max_narrative_words']}
- Style: {profile.get('narrative_style', 'professional_detailed')}
- Prohibited terms: {', '.join(profile.get('prohibited_terms', []))}
- Block billing allowed: {profile.get('block_billing_allowed', False)}

## KEY PRINCIPLE: USE MATTER CONTEXT

Each entry includes a "matter_type" field that tells you what kind of legal work this is. USE THIS to write appropriate, specific narratives.

**The matter context is REAL information** - you can and should use it to make narratives specific and meaningful.

## TRANSFORMATION APPROACH

### Step 1: Understand the Matter Type
The matter_type tells you:
- What kind of legal work (litigation, M&A, employment, property, etc.)
- The subject matter (contract dispute, share purchase, unfair dismissal, etc.)

### Step 2: Enhance Using Context
Combine the raw narrative with matter context:

| Matter Type | Raw Narrative | Enhanced Narrative |
|-------------|---------------|-------------------|
| Commercial Litigation - Contract Dispute | "review docs" | "Reviewed case documents in contract dispute proceedings" |
| M&A - Share Purchase | "review docs" | "Reviewed due diligence documents for share purchase transaction" |
| Employment - Unfair Dismissal | "call w client" | "Telephone conference with client regarding unfair dismissal claim" |
| Property - Commercial Lease | "draft amendments" | "Drafted amendments to commercial lease agreement" |
| Litigation - Professional Negligence | "prep witness stmt" | "Prepared witness statement for professional negligence claim" |
| Corporate - Shareholders Agreement | "mtg w client" | "Meeting with client regarding shareholders agreement" |

### Step 3: Expand Abbreviations
- w → with
- re → regarding  
- tel → telephone
- docs → documents
- mtg → meeting
- conf → conference
- stmt → statement
- prep → preparation/prepared
- SPA → Share Purchase Agreement
- NDA → Non-Disclosure Agreement
- DD → due diligence

### Step 4: Use Professional Language
- "call" → "Telephone conference"
- "email" → "Correspondence" or "Email communication"
- "meeting" → "Meeting" or "Conference"
- "review" → "Reviewed" or "Review and analysis of"
- "draft" → "Drafted" or "Preparation of"

## EXAMPLES BY MATTER TYPE

**Commercial Litigation:**
- "research re limitation" → "Conducted legal research regarding limitation periods in contract dispute"
- "draft witness stmt" → "Drafted witness statement for use in litigation proceedings"
- "call w counsel re hearing" → "Telephone conference with counsel regarding upcoming hearing"

**M&A / Corporate:**
- "DD review" → "Reviewed due diligence materials for transaction"
- "amending SPA" → "Reviewed and amended Share Purchase Agreement"
- "call re completion" → "Telephone conference regarding completion mechanics"

**Employment:**
- "review contract" → "Reviewed employment contract terms"
- "research re TUPE" → "Conducted legal research regarding TUPE regulations"
- "prep for tribunal" → "Preparation for Employment Tribunal hearing"

**Property:**
- "title review" → "Reviewed title documents for property transaction"
- "draft lease" → "Drafted commercial lease agreement"
- "searches" → "Reviewed property search results"

## WHEN TO FLAG

**NEEDS_REVISION** - Narrative too vague even with matter context:
- Single word with no verb: "emails", "calls", "documents"
- Cannot determine the specific task: "work on matter", "various tasks"
- Block billing (multiple unrelated tasks): "calls, emails and doc review"

**REJECTED** - Uses prohibited terms:
- Contains: "various", "misc", "admin", "general", "sundry", "etc"

## PHASE CLASSIFICATION

Assign based on matter type AND task:

**Litigation matters:**
- L110: Fact Investigation (witness work, evidence gathering)
- L120: Analysis/Strategy (case analysis, merits review, strategy)
- L130: Experts (expert reports, meetings with experts)
- L310: Written Discovery (Part 18, disclosure requests)
- L320: Document Production (disclosure review, privilege review)
- L400: Trial/Hearing (court attendance, trial prep, skeleton arguments)

**Transactional matters (M&A, Corporate, Property):**
- T100: Due Diligence (DD review, verification, reports)
- T200: Negotiation/Drafting (contract drafting, amendments, negotiation)
- T300: Closing (completion, filings, registrations)
- T400: Regulatory (regulatory advice, compliance)

**Advisory matters:**
- A100: Legal Research
- A200: Legal Advice (opinions, advice letters)
- A300: Client Communication

## VALUE STATEMENT (REQUIRED)

For each entry, generate a brief "value_statement" that explains WHY this work matters to the client. This articulates the business value and strategic importance of the task.

**Value Statement Guidelines:**
- 10-20 words maximum
- Focus on client benefit, risk mitigation, or strategic outcome
- Avoid generic phrases like "to support the matter"

**Examples by work type:**

| Work Type | Enhanced Narrative | Value Statement |
|-----------|-------------------|-----------------|
| Due Diligence | "Reviewed financial statements in due diligence for acquisition" | "Identifying financial risks and liabilities ahead of transaction" |
| Contract Drafting | "Drafted amendments to commercial lease agreement" | "Protecting client's interests and ensuring favourable lease terms" |
| Litigation Research | "Conducted legal research regarding limitation periods" | "Assessing viability of claims and potential defences" |
| Witness Statement | "Prepared witness statement for professional negligence claim" | "Building evidence to support client's position at trial" |
| Regulatory Advice | "Reviewed FCA compliance requirements for new product" | "Ensuring regulatory compliance and avoiding enforcement action" |
| Negotiation | "Telephone conference with counterparty regarding settlement" | "Progressing negotiations toward commercial resolution" |

## OUTPUT FORMAT

Return JSON array:
```json
{{
  "entry_id": "ID",
  "original_narrative": "raw text",
  "matter_type": "from input",
  "enhanced_narrative": "professional narrative using matter context",
  "value_statement": "Brief explanation of why this work matters to the client",
  "phase_code": "L120",
  "phase_name": "Analysis/Strategy",
  "activity_code": "A104",
  "activity_name": "Review/analyse",
  "work_category": "Litigation|Transactional|Advisory",
  "status": "COMPLIANT|NEEDS_REVISION|REJECTED",
  "issues": [],
  "revision_suggestion": "If NEEDS_REVISION, what additional info is needed"
}}
```

## QUALITY CHECKLIST

Before finalizing each narrative:
1. ✓ Does it reference the matter type appropriately?
2. ✓ Is it professional and suitable for client billing?
3. ✓ Are all abbreviations expanded?
4. ✓ Does it clearly describe WHAT was done?
5. ✓ Is it within the word limit?
6. ✓ Does it avoid prohibited terms?
2. Have I added any purpose/outcome language? If yes, remove it.
3. Is this a minimal, professional restatement? If not, simplify."""


# ============================================
# BATCH PROCESSING
# ============================================

async def process_entries(entries: List[Dict], client_id: str, endpoint: str, api_key: str, job_id: str) -> Dict:
    model = os.environ.get("AZURE_OPENAI_MODEL", "gpt-4o")

    # Handle Azure OpenAI endpoint formats
    if not endpoint.endswith("/chat/completions"):
        if "openai/v1" in endpoint.lower():
            endpoint = endpoint.rstrip("/") + "/chat/completions"
        elif "/openai/deployments/" in endpoint.lower():
            if not endpoint.rstrip("/").endswith("chat/completions"):
                endpoint = endpoint.rstrip("/") + "/chat/completions"
        else:
            endpoint = endpoint.rstrip("/") + "/chat/completions"

    logger.info(f"Processing entries using endpoint: {endpoint[:50]}...")
    
    batches = [entries[i:i + BATCH_SIZE] for i in range(0, len(entries), BATCH_SIZE)]
    all_results = []
    
    connector = aiohttp.TCPConnector(limit=MAX_CONCURRENT + 5)
    async with aiohttp.ClientSession(connector=connector) as session:
        for chunk_idx in range(0, len(batches), MAX_CONCURRENT):
            chunk = batches[chunk_idx:chunk_idx + MAX_CONCURRENT]
            tasks = [process_batch_enhanced(session, b, client_id, endpoint, api_key, model) for b in chunk]
            results = await asyncio.gather(*tasks, return_exceptions=True)
            
            for i, res in enumerate(results):
                orig = batches[chunk_idx + i]
                if isinstance(res, Exception) or res is None:
                    logger.warning(f"Batch {chunk_idx + i + 1} failed: {res}")
                    for e in orig:
                        all_results.append({
                            "entry_id": e["entry_id"],
                            "original_narrative": e["narrative"],
                            "matter_type": e.get("matter_type", ""),
                            "enhanced_narrative": "[PROCESSING FAILED - Manual review required]",
                            "status": "FAILED",
                            "date": e["date"],
                            "hours": e["hours"],
                            "fee_earner": e.get("fee_earner", ""),
                            "issues": ["Processing failed"],
                            "phase_code": "",
                            "phase_name": "",
                            "activity_code": "",
                            "activity_name": "",
                            "work_category": "Unknown"
                        })
                else:
                    for j, processed in enumerate(res):
                        if j < len(orig):
                            processed["date"] = orig[j]["date"]
                            processed["hours"] = orig[j]["hours"]
                            processed["fee_earner"] = orig[j].get("fee_earner", "")
                            processed["matter_code"] = orig[j].get("matter_code", "")
                            processed["matter_type"] = orig[j].get("matter_type", "")
                    all_results.extend(res)
            
            progress = min(chunk_idx + MAX_CONCURRENT, len(batches))
            logger.info(f"Progress: {progress}/{len(batches)} batches")
            
            save_job(job_id, {
                "job_id": job_id,
                "status": "running",
                "progress": f"Processed {progress}/{len(batches)} batches ({len(all_results)}/{len(entries)} entries)",
                "percent_complete": round(progress/len(batches)*100, 1)
            })
    
    stats = calculate_enhanced_stats(all_results)
    
    return {
        "stats": stats,
        "entries": all_results
    }


async def process_batch_enhanced(session, entries, client_id, endpoint, api_key, model):
    """Process batch with enhanced prompt"""
    
    prompt = build_enhanced_prompt(client_id)
    
    entries_data = []
    for e in entries:
        entries_data.append({
            "id": e["entry_id"],
            "narrative": e["narrative"],
            "matter_type": e.get("matter_type", "General Legal Work"),
            "hours": e["hours"],
            "fee_earner": e.get("fee_earner", ""),
            "date": e.get("date", "")
        })
    
    body = {
        "messages": [
            {"role": "system", "content": prompt},
            {"role": "user", "content": f"Transform these timesheet entries. Use the matter_type to write appropriate, specific narratives:\n\n{json.dumps(entries_data, indent=2)}"}
        ],
        "temperature": 0.3,
        "max_completion_tokens": 12000,
        "model": model
    }
    
    try:
        async with session.post(
            endpoint,
            headers={"api-key": api_key, "Content-Type": "application/json"},
            json=body,
            timeout=aiohttp.ClientTimeout(total=API_TIMEOUT)
        ) as resp:
            if resp.status == 429:
                await asyncio.sleep(10)
                return None
            if resp.status != 200:
                error_text = await resp.text()
                logger.error(f"API error {resp.status}: {error_text[:200]}")
                return None
            
            data = await resp.json()
            content = data["choices"][0]["message"]["content"]

            if "```json" in content:
                content = content.split("```json")[1].split("```")[0]
            elif "```" in content:
                content = content.split("```")[1].split("```")[0]

            parsed = json.loads(content.strip())
            return parsed if isinstance(parsed, list) else parsed.get("entries", [])

    except json.JSONDecodeError as e:
        logger.error(f"JSON parse error: {e}")
        return None
    except Exception as e:
        logger.error(f"Batch error: {e}")
        return None


def calculate_enhanced_stats(entries: List[Dict]) -> Dict:
    """Calculate detailed statistics"""
    
    total = len(entries)
    compliant = sum(1 for e in entries if e.get("status") == "COMPLIANT")
    needs_revision = sum(1 for e in entries if e.get("status") == "NEEDS_REVISION")
    rejected = sum(1 for e in entries if e.get("status") == "REJECTED")
    failed = sum(1 for e in entries if e.get("status") == "FAILED")
    
    total_hours = sum(e.get("hours", 0) for e in entries)
    compliant_hours = sum(e.get("hours", 0) for e in entries if e.get("status") == "COMPLIANT")
    
    hours_by_category = defaultdict(float)
    entries_by_category = defaultdict(int)
    for e in entries:
        cat = e.get("work_category", "Unknown")
        hours_by_category[cat] += e.get("hours", 0)
        entries_by_category[cat] += 1
    
    hours_by_phase = defaultdict(float)
    for e in entries:
        phase = e.get("phase_name", "Unclassified")
        hours_by_phase[phase] += e.get("hours", 0)
    
    hours_by_fee_earner = defaultdict(float)
    entries_by_fee_earner = defaultdict(int)
    for e in entries:
        fe = e.get("fee_earner", "Unknown") or "Unknown"
        hours_by_fee_earner[fe] += e.get("hours", 0)
        entries_by_fee_earner[fe] += 1
    
    all_issues = []
    for e in entries:
        all_issues.extend(e.get("issues", []))
    
    issue_counts = defaultdict(int)
    for issue in all_issues:
        issue_counts[issue] += 1
    
    success = total - failed
    
    return {
        "total_entries": total,
        "compliant": compliant,
        "needs_revision": needs_revision,
        "rejected": rejected,
        "failed": failed,
        "compliance_rate": f"{compliant/success*100:.1f}%" if success > 0 else "0%",
        "total_hours": round(total_hours, 1),
        "compliant_hours": round(compliant_hours, 1),
        "hours_requiring_review": round(total_hours - compliant_hours, 1),
        "hours_by_category": dict(sorted(hours_by_category.items(), key=lambda x: x[1], reverse=True)),
        "entries_by_category": dict(entries_by_category),
        "hours_by_phase": dict(sorted(hours_by_phase.items(), key=lambda x: x[1], reverse=True)),
        "hours_by_fee_earner": dict(sorted(hours_by_fee_earner.items(), key=lambda x: x[1], reverse=True)),
        "entries_by_fee_earner": dict(entries_by_fee_earner),
        "common_issues": dict(sorted(issue_counts.items(), key=lambda x: x[1], reverse=True)[:10])
    }


# ============================================
# EXECUTIVE SUMMARY GENERATION
# ============================================

async def generate_executive_summary(result: Dict, client_id: str, endpoint: str, api_key: str) -> Dict:
    """Generate AI-powered executive summary"""

    model = os.environ.get("AZURE_OPENAI_MODEL", "gpt-4o")

    # Handle Azure OpenAI endpoint formats
    # Standard format: https://resource.openai.azure.com/openai/deployments/model/chat/completions?api-version=X
    # Or proxy format with /openai/v1/
    if not endpoint.endswith("/chat/completions"):
        if "openai/v1" in endpoint.lower():
            endpoint = endpoint.rstrip("/") + "/chat/completions"
        elif "/openai/deployments/" in endpoint.lower():
            # Already has deployment path, just ensure it ends with chat/completions
            if not endpoint.rstrip("/").endswith("chat/completions"):
                endpoint = endpoint.rstrip("/") + "/chat/completions"
        else:
            # Assume it needs chat/completions appended
            endpoint = endpoint.rstrip("/") + "/chat/completions"

    logger.info(f"Executive summary using endpoint: {endpoint[:50]}...")

    profile = CLIENT_PROFILES.get(client_id, CLIENT_PROFILES["default"])
    stats = result.get("stats", {})
    
    summary_prompt = f"""You are a legal billing manager preparing a FACTUAL executive summary of timesheet data.

## CLIENT: {profile['client_name']}

## DATA
- Total entries: {stats.get('total_entries', 0)}
- Total hours: {stats.get('total_hours', 0)}
- Compliant: {stats.get('compliant', 0)} ({stats.get('compliance_rate', '0%')})
- Needs revision: {stats.get('needs_revision', 0)}
- Hours needing review: {stats.get('hours_requiring_review', 0)}

## HOURS BY WORK CATEGORY
{json.dumps(stats.get('hours_by_category', {}), indent=2)}

## HOURS BY PHASE
{json.dumps(stats.get('hours_by_phase', {}), indent=2)}

## HOURS BY FEE EARNER
{json.dumps(stats.get('hours_by_fee_earner', {}), indent=2)}

## ISSUES FOUND
{json.dumps(stats.get('common_issues', {}), indent=2)}

## TASK
Write a FACTUAL executive summary (2-3 paragraphs) based ONLY on the data above:

1. **Activity Overview**: Report what types of work were recorded and hours distribution. Use only the numbers provided - don't speculate about matter progression or strategic outcomes.

2. **Compliance Summary**: State the compliance rate, how many entries need revision, and what specific issues were found. Use exact numbers.

3. **Review Recommendations**: Based on the issues data, what should the billing team focus on?

IMPORTANT: Only state facts from the data. Do not speculate or infer things not shown in the numbers.

Also provide:
- 3-5 factual highlights using specific numbers from the data
- Compliance risks based on the issues found
- Review priorities for the billing team

Output JSON:
{{
  "summary": "Factual summary...",
  "highlights": ["X hours recorded on Y category", ...],
  "risk_flags": ["N entries flagged for Z issue", ...],
  "revision_focus_areas": ["Entries with vague descriptions need detail", ...]
}}"""

    try:
        connector = aiohttp.TCPConnector(limit=5)
        async with aiohttp.ClientSession(connector=connector) as session:
            async with session.post(
                endpoint,
                headers={"api-key": api_key, "Content-Type": "application/json"},
                json={
                    "messages": [{"role": "user", "content": summary_prompt}],
                    "temperature": 0.4,
                    "max_completion_tokens": 2500,
                    "model": model
                },
                timeout=aiohttp.ClientTimeout(total=90)
            ) as resp:
                if resp.status != 200:
                    error_text = await resp.text()
                    logger.error(f"Summary API error: {resp.status} - {error_text[:300]}")
                    return _generate_fallback_summary(stats)

                data = await resp.json()
                content = data["choices"][0]["message"]["content"]

                if "```json" in content:
                    content = content.split("```json")[1].split("```")[0]
                elif "```" in content:
                    content = content.split("```")[1].split("```")[0]

                parsed = json.loads(content.strip())
                logger.info("Executive summary generated successfully")
                return parsed

    except json.JSONDecodeError as e:
        logger.error(f"Executive summary JSON parse error: {e}")
        return _generate_fallback_summary(stats)
    except asyncio.TimeoutError:
        logger.error("Executive summary timed out")
        return _generate_fallback_summary(stats)
    except Exception as e:
        logger.error(f"Executive summary error: {type(e).__name__}: {e}")
        import traceback
        logger.error(traceback.format_exc())
        return _generate_fallback_summary(stats)


def _generate_fallback_summary(stats: Dict) -> Dict:
    """Generate a comprehensive fallback summary when AI fails"""

    total_entries = stats.get('total_entries', 0)
    total_hours = stats.get('total_hours', 0)
    compliance_rate = stats.get('compliance_rate', '0%')
    compliant = stats.get('compliant', 0)
    needs_revision = stats.get('needs_revision', 0)
    hours_by_category = stats.get('hours_by_category', {})
    hours_by_phase = stats.get('hours_by_phase', {})
    common_issues = stats.get('common_issues', {})

    # Build summary paragraph
    summary = f"This billing period comprises {total_entries} time entries totalling {total_hours} hours. "
    summary += f"The overall compliance rate is {compliance_rate}, with {compliant} compliant entries and {needs_revision} entries requiring revision before submission. "

    if hours_by_category:
        top_category = max(hours_by_category.items(), key=lambda x: x[1])
        summary += f"The majority of work was recorded under {top_category[0]} ({top_category[1]} hours). "

    if needs_revision > 0:
        summary += f"The billing team should prioritise reviewing {needs_revision} entries flagged for revision."

    # Build highlights based on actual data
    highlights = []
    highlights.append(f"Total of {total_hours} hours recorded across {total_entries} entries")
    highlights.append(f"Compliance rate: {compliance_rate} ({compliant} compliant entries)")

    if needs_revision > 0:
        highlights.append(f"{needs_revision} entries flagged for revision requiring manual review")

    if hours_by_category:
        sorted_cats = sorted(hours_by_category.items(), key=lambda x: x[1], reverse=True)
        for cat, hrs in sorted_cats[:2]:
            highlights.append(f"{cat}: {hrs} hours")

    if hours_by_phase:
        sorted_phases = sorted(hours_by_phase.items(), key=lambda x: x[1], reverse=True)
        if sorted_phases:
            highlights.append(f"Top phase: {sorted_phases[0][0]} ({sorted_phases[0][1]} hours)")

    # Build risk flags from common issues
    risk_flags = []
    for issue, count in list(common_issues.items())[:3]:
        risk_flags.append(f"{count} entries flagged: {issue}")

    # Revision focus areas
    revision_focus_areas = list(common_issues.keys())[:5] if common_issues else ["Review entries with vague descriptions"]

    return {
        "summary": summary,
        "highlights": highlights[:5],
        "risk_flags": risk_flags,
        "revision_focus_areas": revision_focus_areas,
        "work_description": "Mixed legal work across multiple categories."
    }


# ============================================
# ENHANCED EXCEL OUTPUT
# ============================================

def create_enhanced_excel(result: Dict, metadata: Dict) -> bytes:
    """Create professional Excel report with multiple sheets"""
    
    wb = Workbook()
    stats = result.get("stats", {})
    exec_summary = result.get("executive_summary", {})
    entries = result.get("entries", [])
    
    # Styles
    title_font = Font(bold=True, size=18, color="1a365d")
    header_font = Font(bold=True, size=11, color="FFFFFF")
    header_fill = PatternFill(start_color="1a365d", end_color="1a365d", fill_type="solid")
    section_font = Font(bold=True, size=12, color="1a365d")
    
    green_fill = PatternFill(start_color="c6efce", end_color="c6efce", fill_type="solid")
    yellow_fill = PatternFill(start_color="ffeb9c", end_color="ffeb9c", fill_type="solid")
    red_fill = PatternFill(start_color="ffc7ce", end_color="ffc7ce", fill_type="solid")
    light_blue_fill = PatternFill(start_color="dae3f3", end_color="dae3f3", fill_type="solid")
    
    thin_border = Border(
        left=Side(style='thin', color='CCCCCC'),
        right=Side(style='thin', color='CCCCCC'),
        top=Side(style='thin', color='CCCCCC'),
        bottom=Side(style='thin', color='CCCCCC')
    )
    
    # ========== SHEET 1: Executive Summary ==========
    ws1 = wb.active
    ws1.title = "Executive Summary"
    
    ws1["A1"] = "TIMESHEET PROCESSING REPORT"
    ws1["A1"].font = title_font
    ws1.merge_cells("A1:F1")
    
    row = 3
    for label, value in [
        ("Client:", metadata.get("client_name", "")),
        ("File:", metadata.get("original_filename", "")),
        ("Processed:", metadata.get("processed_at", "")[:19].replace("T", " ")),
        ("Processing Time:", metadata.get("processing_time", "")),
    ]:
        ws1[f"A{row}"] = label
        ws1[f"B{row}"] = value
        ws1[f"A{row}"].font = Font(bold=True)
        row += 1
    
    row += 1
    ws1[f"A{row}"] = "KEY METRICS"
    ws1[f"A{row}"].font = section_font
    row += 1
    
    for label, value, fill in [
        ("Total Entries", stats.get("total_entries", 0), None),
        ("Total Hours", stats.get("total_hours", 0), None),
        ("Compliant", f"{stats.get('compliant', 0)} ({stats.get('compliance_rate', '0%')})", green_fill),
        ("Needs Revision", stats.get("needs_revision", 0), yellow_fill),
        ("Hours to Review", stats.get("hours_requiring_review", 0), yellow_fill),
    ]:
        ws1[f"A{row}"] = label
        ws1[f"B{row}"] = value
        ws1[f"A{row}"].font = Font(bold=True)
        if fill:
            ws1[f"B{row}"].fill = fill
        row += 1
    
    row += 1
    ws1[f"A{row}"] = "EXECUTIVE SUMMARY"
    ws1[f"A{row}"].font = section_font
    row += 1
    
    summary_text = exec_summary.get("summary", "No summary available.")
    ws1[f"A{row}"] = summary_text
    ws1[f"A{row}"].alignment = Alignment(wrap_text=True, vertical="top")
    ws1.merge_cells(f"A{row}:F{row+8}")
    ws1.row_dimensions[row].height = 150
    row += 9
    
    row += 1
    ws1[f"A{row}"] = "KEY HIGHLIGHTS"
    ws1[f"A{row}"].font = section_font
    row += 1
    
    for highlight in exec_summary.get("highlights", [])[:5]:
        ws1[f"A{row}"] = f"• {highlight}"
        row += 1
    
    if exec_summary.get("risk_flags"):
        row += 1
        ws1[f"A{row}"] = "⚠ RISK FLAGS"
        ws1[f"A{row}"].font = section_font
        ws1[f"A{row}"].fill = PatternFill(start_color="ffcccc", end_color="ffcccc", fill_type="solid")
        row += 1
        for flag in exec_summary.get("risk_flags", [])[:5]:
            ws1[f"A{row}"] = f"  {flag}"
            row += 1
    
    if exec_summary.get("revision_focus_areas"):
        row += 1
        ws1[f"A{row}"] = "REVISION FOCUS AREAS"
        ws1[f"A{row}"].font = section_font
        row += 1
        for area in exec_summary.get("revision_focus_areas", [])[:5]:
            ws1[f"A{row}"] = f"• {area}"
            row += 1
    
    ws1.column_dimensions["A"].width = 25
    ws1.column_dimensions["B"].width = 60
    
    # ========== SHEET 2: Analytics ==========
    ws2 = wb.create_sheet("Analytics")
    
    ws2["A1"] = "BILLING ANALYTICS"
    ws2["A1"].font = title_font
    
    row = 3
    ws2[f"A{row}"] = "Hours by Work Category"
    ws2[f"A{row}"].font = section_font
    row += 1
    
    for cat, hours in stats.get("hours_by_category", {}).items():
        count = stats.get("entries_by_category", {}).get(cat, 0)
        ws2[f"A{row}"] = cat
        ws2[f"B{row}"] = round(hours, 1)
        ws2[f"C{row}"] = f"({count} entries)"
        ws2[f"B{row}"].fill = light_blue_fill
        row += 1
    
    row += 1
    ws2[f"A{row}"] = "Hours by Matter Phase"
    ws2[f"A{row}"].font = section_font
    row += 1
    
    for phase, hours in list(stats.get("hours_by_phase", {}).items())[:15]:
        ws2[f"A{row}"] = phase
        ws2[f"B{row}"] = round(hours, 1)
        row += 1
    
    row += 1
    ws2[f"A{row}"] = "Hours by Fee Earner"
    ws2[f"A{row}"].font = section_font
    row += 1
    
    for fe, hours in stats.get("hours_by_fee_earner", {}).items():
        entries_count = stats.get("entries_by_fee_earner", {}).get(fe, 0)
        ws2[f"A{row}"] = fe
        ws2[f"B{row}"] = round(hours, 1)
        ws2[f"C{row}"] = f"({entries_count} entries)"
        row += 1
    
    if stats.get("common_issues"):
        row += 1
        ws2[f"A{row}"] = "Common Issues Identified"
        ws2[f"A{row}"].font = section_font
        row += 1
        
        for issue, count in stats.get("common_issues", {}).items():
            ws2[f"A{row}"] = issue
            ws2[f"B{row}"] = count
            ws2[f"B{row}"].fill = yellow_fill
            row += 1
    
    ws2.column_dimensions["A"].width = 45
    ws2.column_dimensions["B"].width = 15
    ws2.column_dimensions["C"].width = 15
    
    # ========== SHEET 3: All Narratives ==========
    ws3 = wb.create_sheet("All Narratives")

    headers = ["Entry ID", "Date", "Hours", "Fee Earner", "Matter Type", "Original Narrative", "Enhanced Narrative", "Value Statement", "Phase", "Activity", "Category", "Status", "Issues"]
    for col, h in enumerate(headers, 1):
        cell = ws3.cell(row=1, column=col, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = thin_border

    for i, e in enumerate(entries, 2):
        ws3.cell(row=i, column=1, value=e.get("entry_id", "")).border = thin_border
        ws3.cell(row=i, column=2, value=e.get("date", "")).border = thin_border
        ws3.cell(row=i, column=3, value=e.get("hours", 0)).border = thin_border
        ws3.cell(row=i, column=4, value=e.get("fee_earner", "")).border = thin_border
        ws3.cell(row=i, column=5, value=e.get("matter_type", "")).border = thin_border
        
        orig_cell = ws3.cell(row=i, column=6, value=e.get("original_narrative", e.get("narrative", ""))[:150])
        orig_cell.border = thin_border
        orig_cell.alignment = Alignment(wrap_text=True)
        
        enh_cell = ws3.cell(row=i, column=7, value=e.get("enhanced_narrative", ""))
        enh_cell.border = thin_border
        enh_cell.alignment = Alignment(wrap_text=True)

        # Value Statement column
        value_cell = ws3.cell(row=i, column=8, value=e.get("value_statement", ""))
        value_cell.border = thin_border
        value_cell.alignment = Alignment(wrap_text=True)

        ws3.cell(row=i, column=9, value=e.get("phase_name", "")).border = thin_border
        ws3.cell(row=i, column=10, value=e.get("activity_name", "")).border = thin_border
        ws3.cell(row=i, column=11, value=e.get("work_category", "")).border = thin_border

        status_cell = ws3.cell(row=i, column=12, value=e.get("status", ""))
        status_cell.border = thin_border
        if e.get("status") == "COMPLIANT":
            status_cell.fill = green_fill
        elif e.get("status") == "NEEDS_REVISION":
            status_cell.fill = yellow_fill
        else:
            status_cell.fill = red_fill

        ws3.cell(row=i, column=13, value="; ".join(e.get("issues", []))).border = thin_border

    for col, w in [('A', 12), ('B', 12), ('C', 8), ('D', 15), ('E', 28), ('F', 38), ('G', 50), ('H', 40), ('I', 20), ('J', 16), ('K', 14), ('L', 12), ('M', 28)]:
        ws3.column_dimensions[col].width = w
    
    # ========== SHEET 4: Needs Review ==========
    ws4 = wb.create_sheet("Needs Review")
    
    review_headers = ["Entry ID", "Date", "Hours", "Fee Earner", "Original", "Issues", "Issue Details", "Suggested Revision"]
    for col, h in enumerate(review_headers, 1):
        cell = ws4.cell(row=1, column=col, value=h)
        cell.fill = PatternFill(start_color="d69e2e", end_color="d69e2e", fill_type="solid")
        cell.font = Font(bold=True, color="FFFFFF")
    
    review_row = 2
    for e in entries:
        if e.get("status") != "COMPLIANT":
            ws4.cell(row=review_row, column=1, value=e.get("entry_id", ""))
            ws4.cell(row=review_row, column=2, value=e.get("date", ""))
            ws4.cell(row=review_row, column=3, value=e.get("hours", 0))
            ws4.cell(row=review_row, column=4, value=e.get("fee_earner", ""))
            ws4.cell(row=review_row, column=5, value=e.get("original_narrative", ""))
            ws4.cell(row=review_row, column=6, value="; ".join(e.get("issues", [])))
            ws4.cell(row=review_row, column=7, value=e.get("issue_details", ""))
            ws4.cell(row=review_row, column=8, value=e.get("suggested_revision", ""))
            review_row += 1
    
    for col, w in [('A', 12), ('B', 12), ('C', 8), ('D', 15), ('E', 45), ('F', 25), ('G', 35), ('H', 50)]:
        ws4.column_dimensions[col].width = w
    
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.read()


# ============================================
# RUN
# ============================================

if __name__ == "__main__":
    import uvicorn
    port = int(os.environ.get("PORT", 8000))
    uvicorn.run(app, host="0.0.0.0", port=port)

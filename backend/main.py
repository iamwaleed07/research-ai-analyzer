from fastapi import FastAPI, File, UploadFile, HTTPException
from fastapi.responses import FileResponse
from typing import List, Dict, Any
import uvicorn
import os
import tempfile
import shutil
from pathlib import Path
import logging
from datetime import datetime
import time

# Import our custom modules
from services.pdf_processor import PDFProcessor
from services.embedding_service import EmbeddingService
from services.scoring_service import ScoringService
from services.excel_service import ExcelService
from config.settings import Settings

# Configure logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Initialize settings
settings = Settings()

# Initialize FastAPI app
app = FastAPI(
    title="APPRAISE-AI Research Paper Scoring API",
    description="API for processing and scoring research papers using APPRAISE-AI criteria",
    version="1.0.0"
)

# Initialize services
pdf_processor = PDFProcessor()
embedding_service = EmbeddingService(settings.gemini_api_key)
scoring_service = ScoringService(settings.gemini_api_key)
excel_service = ExcelService()

@app.on_event("startup")
async def startup_event():
    """Initialize services on startup"""
    logger.info("Starting APPRAISE-AI Research Paper Scoring API")
    # Ensure necessary directories exist
    os.makedirs("temp", exist_ok=True)
    os.makedirs("embeddings", exist_ok=True)
    os.makedirs("outputs", exist_ok=True)

@app.get("/")
async def root():
    """Root endpoint"""
    return {"message": "APPRAISE-AI Research Paper Scoring API", "version": "1.0.0"}

@app.post("/process-papers/")
async def process_research_papers(files: List[UploadFile] = File(...)):
    """
    Process multiple PDF research papers and generate individual APPRAISE-AI scoring Excel files
    """
    # Start timing the entire process
    start_time = time.time()
    logger.info(f"Starting processing of {len(files)} papers at {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    
    try:
        # Validate files
        for file in files:
            if not file.filename.endswith('.pdf'):
                raise HTTPException(status_code=400, detail=f"File {file.filename} is not a PDF")
        
        # Create temporary directory for this request
        temp_dir = tempfile.mkdtemp(prefix="papers_", dir="temp")
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        output_dir = Path("outputs") / f"appraise_ai_results_{timestamp}"
        output_dir.mkdir(exist_ok=True)
        
        results = []
        download_urls = []
        paper_processing_times = []
        
        for i, file in enumerate(files):
            paper_start_time = time.time()
            logger.info(f"Processing file {i+1}/{len(files)}: {file.filename}")
            
            # Save uploaded file temporarily
            temp_file_path = Path(temp_dir) / file.filename
            with open(temp_file_path, "wb") as buffer:
                shutil.copyfileobj(file.file, buffer)
            
            # Process single PDF
            paper_result = await process_single_paper(str(temp_file_path), file.filename)
            results.append(paper_result)
            
            # Calculate processing time for this paper
            paper_end_time = time.time()
            paper_processing_time = paper_end_time - paper_start_time
            paper_processing_times.append({
                "filename": file.filename,
                "processing_time_seconds": round(paper_processing_time, 2),
                "processing_time_minutes": round(paper_processing_time / 60, 2)
            })
            
            logger.info(f"Completed processing {file.filename} in {paper_processing_time:.2f} seconds")
            
            # Generate individual Excel file for this paper
            safe_filename = Path(file.filename).stem.replace(' ', '_').replace('-', '_')[:50]
            excel_filename = f"APPRAISE_AI_{safe_filename}_{timestamp}.xlsx"
            excel_file_path = output_dir / excel_filename
            
            # Create APPRAISE-AI Excel file
            excel_service.create_appraise_ai_excel([paper_result], str(excel_file_path))
            
            download_urls.append({
                "paper": file.filename,
                "excel_file": excel_filename,
                "download_url": f"/download/{excel_filename}"
            })
        
        # Create combined summary Excel file
        excel_start_time = time.time()
        logger.info("Creating combined summary Excel file...")
        
        combined_excel_filename = f"APPRAISE_AI_Combined_Summary_{timestamp}.xlsx"
        combined_excel_path = output_dir / combined_excel_filename
        excel_service.create_appraise_ai_excel(results, str(combined_excel_path))
        
        excel_end_time = time.time()
        excel_processing_time = excel_end_time - excel_start_time
        
        download_urls.append({
            "paper": "Combined Summary",
            "excel_file": combined_excel_filename,
            "download_url": f"/download/{combined_excel_filename}"
        })
        
        # Cleanup temporary files
        shutil.rmtree(temp_dir)
        
        # Calculate total processing time
        end_time = time.time()
        total_processing_time = end_time - start_time
        
        # Calculate average processing time per paper
        avg_processing_time = total_processing_time / len(files) if files else 0
        
        logger.info(f"Completed processing all {len(files)} papers in {total_processing_time:.2f} seconds ({total_processing_time/60:.2f} minutes)")
        
        return {
            "message": f"Successfully processed {len(files)} papers with APPRAISE-AI scoring",
            "results_summary": [
                {
                    "filename": r["filename"], 
                    "total_score": r["total_score"],
                    "quality_rating": r.get("quality_rating", "Unknown")
                } for r in results
            ],
            "download_files": download_urls,
            "processing_timestamp": timestamp,
            "timing_information": {
                "total_processing_time_seconds": round(total_processing_time, 2),
                "total_processing_time_minutes": round(total_processing_time / 60, 2),
                "total_processing_time_formatted": f"{int(total_processing_time // 60)}m {int(total_processing_time % 60)}s",
                "average_processing_time_per_paper_seconds": round(avg_processing_time, 2),
                "average_processing_time_per_paper_minutes": round(avg_processing_time / 60, 2),
                "excel_generation_time_seconds": round(excel_processing_time, 2),
                "number_of_papers_processed": len(files),
                "processing_started_at": datetime.fromtimestamp(start_time).strftime('%Y-%m-%d %H:%M:%S'),
                "processing_completed_at": datetime.fromtimestamp(end_time).strftime('%Y-%m-%d %H:%M:%S')
            },
            "individual_paper_times": paper_processing_times
        }
        
    except Exception as e:
        end_time = time.time()
        total_processing_time = end_time - start_time
        logger.error(f"Error processing papers after {total_processing_time:.2f} seconds: {str(e)}")
        raise HTTPException(status_code=500, detail=str(e))

async def process_single_paper(file_path: str, filename: str) -> Dict[str, Any]:
    """Process a single research paper with APPRAISE-AI scoring"""
    
    paper_start_time = time.time()
    
    try:
        # Extract text from PDF
        text_extraction_start = time.time()
        logger.info(f"Extracting text from {filename}")
        text_content = pdf_processor.extract_text(file_path)
        text_extraction_time = time.time() - text_extraction_start
        
        # Create embeddings and store in FAISS
        embedding_start = time.time()
        logger.info(f"Creating embeddings for {filename}")
        try:
            embedding_id = await embedding_service.create_and_store_embedding(text_content, filename)
        except Exception as e:
            logger.warning(f"Embedding creation failed for {filename}: {str(e)}")
            embedding_id = None
        embedding_time = time.time() - embedding_start
        
        # Score the paper using APPRAISE-AI criteria
        scoring_start = time.time()
        logger.info(f"Starting APPRAISE-AI scoring for {filename}")
        scoring_result = await scoring_service.score_paper_appraise_ai(text_content, filename)
        scoring_time = time.time() - scoring_start
        
        # Validate that scoring_result is a dictionary
        if not isinstance(scoring_result, dict):
            logger.error(f"Scoring result is not a dictionary for {filename}: {type(scoring_result)}")
            scoring_result = {
                'appraise_ai_scores': {},
                'detailed_feedback': {},
                'paper_analysis': {},
                'overall_assessment': f'Scoring failed - invalid result format: {type(scoring_result)}',
                'total_score': 0.0,
                'percentage_score': 0.0,
                'quality_rating': 'Very Poor',
                'max_possible_score': 34
            }
        
        # Extract components safely with APPRAISE-AI structure
        def safe_extract(key, default):
            value = scoring_result.get(key, default)
            if value is None:
                return default
            return value
        
        appraise_ai_scores = safe_extract('appraise_ai_scores', {})
        detailed_feedback = safe_extract('detailed_feedback', {})
        paper_analysis = safe_extract('paper_analysis', {})
        overall_assessment = str(safe_extract('overall_assessment', 'No assessment available'))
        total_score = safe_extract('total_score', 0.0)
        percentage_score = safe_extract('percentage_score', 0.0)
        quality_rating = safe_extract('quality_rating', 'Very Poor')
        max_possible_score = safe_extract('max_possible_score', 34)
        
        # Ensure numeric values are actually numeric
        try:
            total_score = float(total_score)
        except (ValueError, TypeError):
            logger.warning(f"Invalid total_score for {filename}: {total_score}")
            total_score = 0.0
        
        try:
            percentage_score = float(percentage_score)
        except (ValueError, TypeError):
            logger.warning(f"Invalid percentage_score for {filename}: {percentage_score}")
            percentage_score = 0.0
        
        # Ensure dictionaries are actually dictionaries
        if not isinstance(appraise_ai_scores, dict):
            logger.warning(f"appraise_ai_scores is not a dict for {filename}: {type(appraise_ai_scores)}")
            appraise_ai_scores = {}
        
        if not isinstance(detailed_feedback, dict):
            logger.warning(f"detailed_feedback is not a dict for {filename}: {type(detailed_feedback)}")
            detailed_feedback = {}
        
        if not isinstance(paper_analysis, dict):
            logger.warning(f"paper_analysis is not a dict for {filename}: {type(paper_analysis)}")
            paper_analysis = {}
        
        # Calculate total processing time for this paper
        paper_end_time = time.time()
        paper_total_time = paper_end_time - paper_start_time
        
        result = {
            "filename": filename,
            "embedding_id": embedding_id,
            "text_length": len(text_content),
            "appraise_ai_scores": appraise_ai_scores,
            "detailed_feedback": detailed_feedback,
            "paper_analysis": paper_analysis,
            "overall_assessment": overall_assessment,
            "total_score": total_score,
            "percentage_score": percentage_score,
            "quality_rating": quality_rating,
            "max_possible_score": max_possible_score,
            "processed_at": datetime.now().isoformat(),
            "processing_times": {
                "text_extraction_seconds": round(text_extraction_time, 2),
                "embedding_creation_seconds": round(embedding_time, 2),
                "scoring_analysis_seconds": round(scoring_time, 2),
                "total_processing_seconds": round(paper_total_time, 2),
                "total_processing_minutes": round(paper_total_time / 60, 2)
            }
        }
        
        logger.info(f"Successfully processed {filename}: {total_score}/{max_possible_score} ({percentage_score:.1f}%) in {paper_total_time:.2f} seconds")
        return result
        
    except Exception as e:
        paper_end_time = time.time()
        paper_total_time = paper_end_time - paper_start_time
        logger.error(f"Error processing paper {filename} after {paper_total_time:.2f} seconds: {str(e)}")
        return {
            "filename": filename,
            "embedding_id": None,
            "text_length": 0,
            "appraise_ai_scores": {},
            "detailed_feedback": {},
            "paper_analysis": {},
            "overall_assessment": f"Processing failed: {str(e)}",
            "total_score": 0.0,
            "percentage_score": 0.0,
            "quality_rating": "Very Poor",
            "max_possible_score": 34.0,
            "processed_at": datetime.now().isoformat(),
            "processing_times": {
                "text_extraction_seconds": 0,
                "embedding_creation_seconds": 0,
                "scoring_analysis_seconds": 0,
                "total_processing_seconds": round(paper_total_time, 2),
                "total_processing_minutes": round(paper_total_time / 60, 2)
            },
            "error": str(e)
        }

@app.get("/download/{filename}")
async def download_file(filename: str):
    """Download generated Excel file"""
    # Search for the file in output directories
    outputs_dir = Path("outputs")
    for subdir in outputs_dir.iterdir():
        if subdir.is_dir():
            file_path = subdir / filename
            if file_path.exists():
                return FileResponse(
                    path=str(file_path),
                    filename=filename,
                    media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
                )
    
    raise HTTPException(status_code=404, detail="File not found")

@app.get("/search-similar/")
async def search_similar_papers(query: str, top_k: int = 5):
    """Search for similar papers using embeddings"""
    try:
        similar_papers = await embedding_service.search_similar(query, top_k)
        return {"query": query, "similar_papers": similar_papers}
    except Exception as e:
        logger.error(f"Error searching similar papers: {str(e)}")
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/health")
async def health_check():
    """Health check endpoint"""
    return {"status": "healthy", "timestamp": datetime.now().isoformat()}

@app.get("/appraise-ai-criteria")
async def get_appraise_ai_criteria():
    """Get APPRAISE-AI scoring criteria information"""
    return scoring_service.get_appraise_ai_criteria()

if __name__ == "__main__":
    uvicorn.run(
        "main:app",
        host="0.0.0.0",
        port=8000,
        reload=True,
        log_level="info"
    )
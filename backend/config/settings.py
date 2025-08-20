from pydantic_settings import BaseSettings
from typing import Optional

class Settings(BaseSettings):
    """Application settings"""
    
    gemini_api_key: str
    faiss_index_path: str = "embeddings/research_papers.index"
    faiss_metadata_path: str = "embeddings/metadata.json"
    temp_dir: str = "temp"
    output_dir: str = "outputs"
    max_file_size: int = 50 * 1024 * 1024  # 50MB
    embedding_dimension: int = 768
    
    # Gemini model settings
    gemini_model: str = "gemini-2.5-flash"
    gemini_embedding_model: str = "models/text-embedding-004"
    
    # Scoring criteria weights
    methodology_weight: float = 0.25
    results_weight: float = 0.25
    innovation_weight: float = 0.20
    clarity_weight: float = 0.15
    references_weight: float = 0.15
    
    class Config:
        env_file = ".env"
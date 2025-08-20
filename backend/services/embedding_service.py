import google.generativeai as genai
import faiss
import numpy as np
import json
import os
import logging
from typing import List, Dict, Any, Optional
from pathlib import Path
import uuid
from datetime import datetime

logger = logging.getLogger(__name__)

class EmbeddingService:
    """Service for creating and managing embeddings with FAISS"""
    
    def __init__(self, api_key: str, dimension: int = 768):
        self.api_key = api_key
        self.dimension = dimension
        self.index_path = "embeddings/research_papers.index"
        self.metadata_path = "embeddings/metadata.json"
        
        # Configure Gemini
        genai.configure(api_key=api_key)
        self.embedding_model = "models/text-embedding-004"
        
        # Initialize FAISS index
        self.index = None
        self.metadata = {}
        
        self._initialize_index()
    
    def _initialize_index(self):
        """Initialize or load existing FAISS index"""
        try:
            # Ensure embeddings directory exists
            os.makedirs("embeddings", exist_ok=True)
            
            if os.path.exists(self.index_path) and os.path.exists(self.metadata_path):
                # Load existing index
                self.index = faiss.read_index(self.index_path)
                with open(self.metadata_path, 'r') as f:
                    self.metadata = json.load(f)
                logger.info(f"Loaded existing FAISS index with {self.index.ntotal} embeddings")
            else:
                # Create new index
                self.index = faiss.IndexFlatIP(self.dimension)  # Inner product for cosine similarity
                self.metadata = {}
                logger.info("Created new FAISS index")
                
        except Exception as e:
            logger.error(f"Error initializing FAISS index: {str(e)}")
            # Create new index as fallback
            self.index = faiss.IndexFlatIP(self.dimension)
            self.metadata = {}
    
    def _save_index(self):
        """Save FAISS index and metadata to disk"""
        try:
            faiss.write_index(self.index, self.index_path)
            with open(self.metadata_path, 'w') as f:
                json.dump(self.metadata, f, indent=2)
            logger.info("FAISS index and metadata saved successfully")
        except Exception as e:
            logger.error(f"Error saving FAISS index: {str(e)}")
            raise
    
    async def create_embedding(self, text: str) -> List[float]:
        """Create embedding for given text using Gemini"""
        try:
            # Split text into chunks if too long (Gemini has token limits)
            max_chars = 30000  # Conservative limit
            
            if len(text) <= max_chars:
                chunks = [text]
            else:
                # Split into overlapping chunks
                chunks = self._split_text(text, max_chars, overlap=1000)
            
            embeddings = []
            
            for chunk in chunks:
                response = genai.embed_content(
                    model=self.embedding_model,
                    content=chunk,
                    task_type="retrieval_document"
                )
                embeddings.append(response['embedding'])
            
            # Average embeddings if multiple chunks
            if len(embeddings) == 1:
                final_embedding = embeddings[0]
            else:
                final_embedding = np.mean(embeddings, axis=0).tolist()
            
            return final_embedding
            
        except Exception as e:
            logger.error(f"Error creating embedding: {str(e)}")
            raise
    
    def _split_text(self, text: str, max_chars: int, overlap: int = 0) -> List[str]:
        """Split text into chunks with optional overlap"""
        if len(text) <= max_chars:
            return [text]
        
        chunks = []
        start = 0
        
        while start < len(text):
            end = start + max_chars
            
            if end >= len(text):
                chunks.append(text[start:])
                break
            
            # Try to break at sentence or paragraph boundary
            chunk = text[start:end]
            last_period = chunk.rfind('.')
            last_newline = chunk.rfind('\n')
            
            break_point = max(last_period, last_newline)
            if break_point > start + max_chars * 0.7:  # Don't break too early
                end = start + break_point + 1
            
            chunks.append(text[start:end])
            start = end - overlap
        
        return chunks
    
    async def create_and_store_embedding(self, text: str, filename: str) -> str:
        """Create embedding and store in FAISS index"""
        try:
            # Create embedding
            embedding = await self.create_embedding(text)
            
            # Generate unique ID
            embedding_id = str(uuid.uuid4())
            
            # Normalize embedding for cosine similarity
            embedding_np = np.array([embedding], dtype=np.float32)
            faiss.normalize_L2(embedding_np)
            
            # Add to FAISS index
            self.index.add(embedding_np)
            
            # Store metadata
            self.metadata[embedding_id] = {
                'filename': filename,
                'text_preview': text[:500],
                'text_length': len(text),
                'created_at': datetime.now().isoformat(),
                'index_position': self.index.ntotal - 1
            }
            
            # Save to disk
            self._save_index()
            
            logger.info(f"Created and stored embedding for {filename}")
            return embedding_id
            
        except Exception as e:
            logger.error(f"Error creating and storing embedding: {str(e)}")
            raise
    
    async def search_similar(self, query: str, top_k: int = 5) -> List[Dict[str, Any]]:
        """Search for similar documents using query embedding"""
        try:
            # Create embedding for query
            query_embedding = await self.create_embedding(query)
            
            # Normalize query embedding
            query_np = np.array([query_embedding], dtype=np.float32)
            faiss.normalize_L2(query_np)
            
            # Search in FAISS index
            if self.index.ntotal == 0:
                return []
            
            k = min(top_k, self.index.ntotal)
            scores, indices = self.index.search(query_np, k)
            
            # Prepare results
            results = []
            for i, (score, idx) in enumerate(zip(scores[0], indices[0])):
                if idx == -1:  # Invalid index
                    continue
                
                # Find metadata by index position
                metadata_entry = None
                for embedding_id, meta in self.metadata.items():
                    if meta.get('index_position') == idx:
                        metadata_entry = meta
                        break
                
                if metadata_entry:
                    results.append({
                        'rank': i + 1,
                        'score': float(score),
                        'filename': metadata_entry['filename'],
                        'text_preview': metadata_entry['text_preview'],
                        'created_at': metadata_entry['created_at']
                    })
            
            return results
            
        except Exception as e:
            logger.error(f"Error searching similar documents: {str(e)}")
            raise
    
    def get_index_stats(self) -> Dict[str, Any]:
        """Get statistics about the FAISS index"""
        return {
            'total_embeddings': self.index.ntotal if self.index else 0,
            'index_dimension': self.dimension,
            'metadata_entries': len(self.metadata),
            'index_file_exists': os.path.exists(self.index_path),
            'metadata_file_exists': os.path.exists(self.metadata_path)
        }
    
    def clear_index(self):
        """Clear all embeddings from index"""
        try:
            self.index.reset()
            self.metadata = {}
            self._save_index()
            logger.info("FAISS index cleared")
        except Exception as e:
            logger.error(f"Error clearing index: {str(e)}")
            raise
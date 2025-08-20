# ScoringService.py
import google.generativeai as genai
import logging
from typing import Dict, Any, List
import json
import re
from datetime import datetime

logger = logging.getLogger(__name__)

class ScoringService:
    """Service for scoring research papers using APPRAISE-AI criteria with Gemini LLM"""
    
    def __init__(self, api_key: str):
        self.api_key = api_key
        genai.configure(api_key=api_key)
        self.model = genai.GenerativeModel('gemini-2.5-flash')
        
        # Define complete APPRAISE-AI scoring criteria (24 items total)
        self.appraise_ai_criteria = {
            # Title (1 point)
            'title_identification': {
                'max_points': 1,
                'description': 'AI terminology, outcome, and target population in title',
                'components': {
                    'ai_terminology': {'points': 0.33, 'description': 'AI terminology present'},
                    'outcome_stated': {'points': 0.33, 'description': 'Outcome clearly stated'},
                    'target_population': {'points': 0.34, 'description': 'Target population identified'}
                }
            },
            # Introduction (2 points)
            'background': {
                'max_points': 1,
                'description': 'Clinical problem and AI literature review',
                'components': {
                    'clinical_context': {'points': 0.5, 'description': 'Clinical context presented'},
                    'literature_synthesis': {'points': 0.5, 'description': 'Literature review provided'}
                }
            },
            'objectives': {
                'max_points': 1,
                'description': 'Clear objectives and target population',
                'components': {
                    'objectives_clarity': {'points': 0.5, 'description': 'Objectives clearly stated'},
                    'target_population_defined': {'points': 0.5, 'description': 'Target population defined'}
                }
            },
            # Methods (25 points)
            'data_source': {
                'max_points': 8,
                'description': 'Dataset source, diversity, and study period',
                'components': {
                    'institution_count': {'points': 2, 'description': 'Number of institutions'},
                    'study_period': {'points': 2, 'description': 'Study period reported'},
                    'follow_up': {'points': 2, 'description': 'Follow-up duration'},
                    'setting_diversity': {'points': 2, 'description': 'Setting diversity'}
                }
            },
            'eligibility_criteria': {
                'max_points': 3,
                'description': 'Inclusion/exclusion criteria',
                'components': {
                    'inclusion_criteria': {'points': 1, 'description': 'Inclusion criteria provided'},
                    'exclusion_criteria': {'points': 1, 'description': 'Exclusion criteria provided'},
                    'details_rationale': {'points': 1, 'description': 'Details and rationale provided'}
                }
            },
            'ground_truth': {
                'max_points': 6,
                'description': 'Ground truth definition and collection',
                'components': {
                    'ground_truth_defined': {'points': 3, 'description': 'Ground truth clearly defined'},
                    'collection_method': {'points': 3, 'description': 'Collection method described'}
                }
            },
            'data_preparation': {
                'max_points': 7,
                'description': 'Data preprocessing and feature engineering',
                'components': {
                    'feature_rationale': {'points': 1.5, 'description': 'Feature selection rationale'},
                    'time_windows': {'points': 1.5, 'description': 'Time windows specified'},
                    'missing_data': {'points': 1.5, 'description': 'Missing data handling'},
                    'transformations': {'points': 1.5, 'description': 'Data transformations'},
                    'feature_selection': {'points': 1, 'description': 'Feature selection methods'}
                }
            },
            'data_splitting': {
                'max_points': 7,
                'description': 'Train/validation/test methodology',
                'components': {
                    'splitting_method': {'points': 3, 'description': 'Splitting method described'},
                    'generalizability_evaluation': {'points': 2, 'description': 'Generalizability evaluation'},
                    'data_leakage_prevention': {'points': 2, 'description': 'Data leakage prevention'}
                }
            },
            # Additional criteria to reach full APPRAISE-AI scope
            'sample_size': {
                'max_points': 5,
                'description': 'Sample size calculation and justification',
                'components': {
                    'sample_size_reported': {'points': 2, 'description': 'Minimum sample size reported'},
                    'events_reported': {'points': 1, 'description': 'Number of events reported'},
                    'calculation_details': {'points': 2, 'description': 'Sample size calculation details'}
                }
            },
            'baseline_comparison': {
                'max_points': 8,
                'description': 'Baseline model comparison',
                'components': {
                    'existing_model': {'points': 3, 'description': 'Existing model comparison'},
                    'regression_model': {'points': 3, 'description': 'Regression model comparison'},
                    'expert_comparison': {'points': 2, 'description': 'Expert/standard of care comparison'}
                }
            },
            'model_description': {
                'max_points': 2,
                'description': 'AI model and software description',
                'components': {
                    'model_type': {'points': 1, 'description': 'AI model type reported'},
                    'software_version': {'points': 1, 'description': 'Software version reported'}
                }
            },
            'hyperparameter_tuning': {
                'max_points': 5,
                'description': 'Hyperparameter optimization',
                'components': {
                    'hyperparameters_listed': {'points': 1, 'description': 'Hyperparameters listed'},
                    'optimization_metric': {'points': 1, 'description': 'Optimization metric specified'},
                    'search_strategy': {'points': 1, 'description': 'Search strategy described'},
                    'search_space': {'points': 2, 'description': 'Search space provided'}
                }
            },
            # Results (17 points)
            'cohort_characteristics': {
                'max_points': 4,
                'description': 'Cohort characteristics and statistics',
                'components': {
                    'cohort_size': {'points': 1.5, 'description': 'Total cohort size reported'},
                    'summary_statistics': {'points': 1.5, 'description': 'Summary statistics provided'},
                    'ground_truth_incidence': {'points': 1, 'description': 'Ground truth incidence reported'}
                }
            },
            'model_specification': {
                'max_points': 3,
                'description': 'Final model specification',
                'components': {
                    'final_model_type': {'points': 1, 'description': 'Final model type reported'},
                    'final_features': {'points': 1, 'description': 'Final features reported'},
                    'final_hyperparameters': {'points': 1, 'description': 'Final hyperparameters reported'}
                }
            },
            'model_evaluation': {
                'max_points': 5,
                'description': 'Model evaluation metrics',
                'components': {
                    'discrimination_measures': {'points': 2, 'description': 'Discrimination measures reported'},
                    'clinical_relevance': {'points': 1, 'description': 'Clinical relevance justified'},
                    'calibration_measures': {'points': 2, 'description': 'Calibration measures reported'}
                }
            },
            'clinical_utility': {
                'max_points': 5,
                'description': 'Clinical utility assessment',
                'components': {
                    'utility_measures': {'points': 5, 'description': 'Clinical utility measures reported'}
                }
            },
            # Discussion and Other (15 points)
            'bias_assessment': {
                'max_points': 6,
                'description': 'Bias assessment across subgroups',
                'components': {
                    'patient_subgroups': {'points': 3, 'description': 'Patient-specific subgroup analysis'},
                    'task_subgroups': {'points': 3, 'description': 'Task-specific subgroup analysis'}
                }
            },
            'error_analysis': {
                'max_points': 4,
                'description': 'Error analysis',
                'components': {
                    'predictive_errors': {'points': 2, 'description': 'Predictive error analysis'},
                    'surprise_errors': {'points': 2, 'description': 'Surprise error analysis'}
                }
            },
            'critical_analysis': {
                'max_points': 5,
                'description': 'Critical analysis and limitations',
                'components': {
                    'interpretation': {'points': 3, 'description': 'Overall interpretation'},
                    'limitations': {'points': 2, 'description': 'Limitations discussed'}
                }
            }
        }
    
    async def score_paper_appraise_ai(self, text: str, filename: str) -> Dict[str, Any]:
        try:
            logger.info(f"Starting APPRAISE-AI scoring for {filename}")
            
            # Extract paper information and analysis
            paper_analysis = await self._analyze_paper_structure(text)
            
            # Score each APPRAISE-AI criterion
            appraise_ai_scores = {}
            detailed_feedback = {}
            
            for criterion, config in self.appraise_ai_criteria.items():
                logger.info(f"Scoring APPRAISE-AI criterion: {criterion}")
                try:
                    score_result = await self._score_appraise_ai_criterion(text, criterion, config, paper_analysis)
                    if isinstance(score_result, dict):
                        appraise_ai_scores[criterion] = score_result.get('score', 0)
                        detailed_feedback[criterion] = score_result
                    else:
                        logger.warning(f"Invalid score result for {criterion}: {type(score_result)}")
                        appraise_ai_scores[criterion] = 0
                        detailed_feedback[criterion] = {
                            'score': 0,
                            'feedback': f'Scoring failed for {criterion}',
                            'component_scores': {},
                            'strengths': [],
                            'weaknesses': ['Scoring system error'],
                            'suggestions': ['Retry scoring']
                        }
                except Exception as e:
                    logger.error(f"Error scoring {criterion}: {str(e)}")
                    appraise_ai_scores[criterion] = 0
                    detailed_feedback[criterion] = {
                        'score': 0,
                        'feedback': f'Error scoring {criterion}: {str(e)}',
                        'component_scores': {},
                        'strengths': [],
                        'weaknesses': ['Scoring error'],
                        'suggestions': ['Retry scoring']
                    }
            
            # Calculate total score out of 34 points
            total_points = sum(appraise_ai_scores.values())
            max_possible_points = sum(config['max_points'] for config in self.appraise_ai_criteria.values())
            
            # Calculate percentage score
            percentage_score = (total_points / max_possible_points) * 100 if max_possible_points > 0 else 0
            
            # Determine quality rating
            quality_rating = self._get_quality_rating(percentage_score)
            
            # Generate overall assessment
            try:
                overall_assessment = await self._generate_appraise_ai_assessment(
                    text, appraise_ai_scores, total_points, percentage_score, quality_rating
                )
            except Exception as e:
                logger.error(f"Error generating assessment: {str(e)}")
                overall_assessment = f"APPRAISE-AI Assessment: Score {total_points}/{max_possible_points} ({percentage_score:.1f}%) - {quality_rating}"
            
            result = {
                'filename': filename,
                'appraise_ai_scores': appraise_ai_scores,
                'detailed_feedback': detailed_feedback,
                'total_score': round(total_points, 2),
                'max_possible_score': max_possible_points,
                'percentage_score': round(percentage_score, 2),
                'quality_rating': quality_rating,
                'overall_assessment': overall_assessment,
                'paper_analysis': paper_analysis,
                'scoring_timestamp': datetime.now().isoformat(),
                'criteria_max_points': {k: v['max_points'] for k, v in self.appraise_ai_criteria.items()}
            }
            
            logger.info(f"APPRAISE-AI scoring completed for {filename}. Score: {total_points}/{max_possible_points} ({percentage_score:.1f}%)")
            return result
            
        except Exception as e:
            logger.error(f"Error in APPRAISE-AI scoring for {filename}: {str(e)}")
            # Return a safe default structure instead of raising
            return {
                'filename': filename,
                'appraise_ai_scores': {criterion: 0 for criterion in self.appraise_ai_criteria.keys()},
                'detailed_feedback': {criterion: {'score': 0, 'feedback': 'Scoring failed', 'component_scores': {}, 'strengths': [], 'weaknesses': ['Error'], 'suggestions': []} for criterion in self.appraise_ai_criteria.keys()},
                'total_score': 0.0,
                'max_possible_score': 34,
                'percentage_score': 0.0,
                'quality_rating': 'Very Poor',
                'overall_assessment': f'Scoring failed: {str(e)}',
                'paper_analysis': {'paper_type': 'unknown', 'research_domain': 'unknown'},
                'scoring_timestamp': datetime.now().isoformat(),
                'criteria_max_points': {k: v['max_points'] for k, v in self.appraise_ai_criteria.items()}
            }
    
    async def _score_appraise_ai_criterion(self, text: str, criterion: str, config: Dict, paper_analysis: Dict) -> Dict[str, Any]:
        """Score a specific APPRAISE-AI criterion"""
        
        prompts = {
            'title_identification': f"""
            Evaluate the TITLE using APPRAISE-AI criteria (Max: {config['max_points']} point):

            SCORING COMPONENTS:
            1. AI terminology (0.33 points): Terms like "artificial intelligence", "AI", "machine learning", "deep learning"
            2. Outcome stated (0.33 points): The predicted outcome is clearly mentioned in title
            3. Target population (0.34 points): Study population is identifiable in title

            PAPER TEXT EXCERPT:
            {text[:15000]}

            Paper Analysis Context:
            - Paper Type: {paper_analysis.get('paper_type', 'Unknown')}
            - Research Domain: {paper_analysis.get('research_domain', 'Unknown')}
            
            Respond ONLY with valid JSON:
            {{
                "score": 0.8,
                "feedback": "detailed assessment of title quality",
                "component_scores": {{
                    "ai_terminology": 0.33,
                    "outcome_stated": 0.25,
                    "target_population": 0.22
                }},
                "strengths": ["specific strength"],
                "weaknesses": ["specific weakness"],
                "suggestions": ["improvement suggestion"]
            }}
            """,
            
            'background': f"""
            Evaluate the BACKGROUND AND INTRODUCTION using APPRAISE-AI criteria (Max: {config['max_points']} point):

            SCORING COMPONENTS:
            1. Clinical context (0.5 points): Clinical problem and AI rationale clearly presented
            2. Literature synthesis (0.5 points): Review of existing AI models for similar problems

            PAPER TEXT EXCERPT:
            {text[:20000]}

            Paper Analysis Context:
            - Main Contribution: {paper_analysis.get('main_contribution', 'Unknown')}
            - Technical Approach: {paper_analysis.get('technical_approach', 'Unknown')}
            
            Respond ONLY with valid JSON:
            {{
                "score": 0.9,
                "feedback": "assessment of background quality",
                "component_scores": {{
                    "clinical_context": 0.45,
                    "literature_synthesis": 0.45
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'objectives': f"""
            Evaluate the OBJECTIVES using APPRAISE-AI criteria (Max: {config['max_points']} point):

            SCORING COMPONENTS:
            1. Objectives clarity (0.5 points): Study objectives clearly stated
            2. Target population defined (0.5 points): Target population and outcome clearly defined

            PAPER TEXT EXCERPT:
            {text[:20000]}
            
            Respond ONLY with valid JSON:
            {{
                "score": 0.8,
                "feedback": "assessment of objectives clarity",
                "component_scores": {{
                    "objectives_clarity": 0.4,
                    "target_population_defined": 0.4
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'data_source': f"""
            Evaluate the DATA SOURCE using APPRAISE-AI criteria (Max: {config['max_points']} points):

            SCORING COMPONENTS:
            1. Institution count (2 points): Single vs multiple institutions
            2. Study period (2 points): Start and end dates reported
            3. Follow-up (2 points): Length of follow-up if applicable
            4. Setting diversity (2 points): Academic, community, international diversity

            PAPER TEXT EXCERPT:
            {text[:25000]}

            Dataset Info: {paper_analysis.get('dataset_info', 'Not specified')}
            
            Respond ONLY with valid JSON:
            {{
                "score": 6.0,
                "feedback": "assessment of data source quality",
                "component_scores": {{
                    "institution_count": 1.5,
                    "study_period": 2.0,
                    "follow_up": 1.0,
                    "setting_diversity": 1.5
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'eligibility_criteria': f"""
            Evaluate the ELIGIBILITY CRITERIA using APPRAISE-AI criteria (Max: {config['max_points']} points):

            SCORING COMPONENTS:
            1. Inclusion criteria (1 point): Clearly provided
            2. Exclusion criteria (1 point): Clearly provided  
            3. Details and rationale (1 point): Appropriate details and rationale

            PAPER TEXT EXCERPT:
            {text[:25000]}
            
            Respond ONLY with valid JSON:
            {{
                "score": 2.5,
                "feedback": "assessment of eligibility criteria",
                "component_scores": {{
                    "inclusion_criteria": 1.0,
                    "exclusion_criteria": 0.8,
                    "details_rationale": 0.7
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'ground_truth': f"""
            Evaluate the GROUND TRUTH DEFINITION using APPRAISE-AI criteria (Max: {config['max_points']} points):

            SCORING COMPONENTS:
            1. Ground truth defined (3 points): Ground truth clearly defined
            2. Collection method (3 points): How ground truth was determined

            PAPER TEXT EXCERPT:
            {text[:25000]}
            
            Respond ONLY with valid JSON:
            {{
                "score": 5.0,
                "feedback": "assessment of ground truth definition",
                "component_scores": {{
                    "ground_truth_defined": 2.5,
                    "collection_method": 2.5
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'data_preparation': f"""
            Evaluate the DATA PREPARATION using APPRAISE-AI criteria (Max: {config['max_points']} points):

            SCORING COMPONENTS:
            1. Feature rationale (1.5 points): Rationale for feature choice
            2. Time windows (1.5 points): Time windows specified
            3. Missing data (1.5 points): Missing data handling
            4. Transformations (1.5 points): Data transformations described
            5. Feature selection (1 point): Feature selection methods

            PAPER TEXT EXCERPT:
            {text[:25000]}

            Algorithms Used: {paper_analysis.get('algorithms_used', [])}
            
            Respond ONLY with valid JSON:
            {{
                "score": 5.5,
                "feedback": "assessment of data preparation",
                "component_scores": {{
                    "feature_rationale": 1.2,
                    "time_windows": 1.0,
                    "missing_data": 1.3,
                    "transformations": 1.5,
                    "feature_selection": 0.5
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'data_splitting': f"""
            Evaluate the DATA SPLITTING using APPRAISE-AI criteria (Max: {config['max_points']} points):

            SCORING COMPONENTS:
            1. Splitting method (3 points): How data was divided into train/validation/test
            2. Generalizability evaluation (2 points): Method to evaluate generalizability
            3. Data leakage prevention (2 points): Data leakage concerns addressed

            PAPER TEXT EXCERPT:
            {text[:25000]}

            Evaluation Methods: {paper_analysis.get('evaluation_methods', [])}
            
            Respond ONLY with valid JSON:
            {{
                "score": 6.0,
                "feedback": "assessment of data splitting methodology",
                "component_scores": {{
                    "splitting_method": 2.5,
                    "generalizability_evaluation": 2.0,
                    "data_leakage_prevention": 1.5
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'sample_size': f"""
            Evaluate the SAMPLE SIZE using APPRAISE-AI criteria (Max: {config['max_points']} points):

            SCORING COMPONENTS:
            1. Minimum sample size reported (2 points): Clearly provided
            2. Minimum number of events reported (1 point): Clearly provided  
            3. Details and rationale for calculation (2 point): Appropriate details and rationale

            PAPER TEXT EXCERPT:
            {text[:25000]}
            
            Respond ONLY with valid JSON:
            {{
                "score": 2.5,
                "feedback": "assessment of sample size",
                "component_scores": {{
                    "sample_size_reported": 1.0,
                    "events_reported": 0.8,
                    "calculation_details": 0.7
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'baseline_comparison': f"""
            Evaluate the BASELINE COMPARISON using APPRAISE-AI criteria (Max: {config['max_points']} points):

            SCORING COMPONENTS:
            1. Existing model (3 points): Used for comparison
            2. Regression model (3 points): Used for comparison
            3. Domain expert (2 points): Used for comparison

            PAPER TEXT EXCERPT:
            {text[:25000]}
            
            Respond ONLY with valid JSON:
            {{
                "score": 5.0,
                "feedback": "assessment of baseline comparison",
                "component_scores": {{
                    "existing_model": 2.5,
                    "regression_model": 2.5
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'model_description': f"""
            Evaluate the MODEL DESCRIPTION using APPRAISE-AI criteria (Max: {config['max_points']} points):

            SCORING COMPONENTS:
            1. Model type (1 point): Reported
            2. Software version (1 point): Reported

            PAPER TEXT EXCERPT:
            {text[:25000]}
            
            Respond ONLY with valid JSON:
            {{
                "score": 1.5,
                "feedback": "assessment of model description",
                "component_scores": {{
                    "model_type": 1.0,
                    "software_version": 0.5
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'hyperparameter_tuning': f"""
            Evaluate the HYPERPARAMETER TUNING using APPRAISE-AI criteria (Max: {config['max_points']} points):

            SCORING COMPONENTS:
            1. Hyperparameters listed (1 point): Listed
            2. Optimization metric (1 point): Specified
            3. Search strategy (1 point): Described
            4. Search space (2 points): Provided

            PAPER TEXT EXCERPT:
            {text[:25000]}
            
            Respond ONLY with valid JSON:
            {{
                "score": 3.5,
                "feedback": "assessment of hyperparameter tuning",
                "component_scores": {{
                    "hyperparameters_listed": 1.0,
                    "optimization_metric": 1.0,
                    "search_strategy": 1.0,
                    "search_space": 0.5
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'cohort_characteristics': f"""
            Evaluate the COHORT CHARACTERISTICS using APPRAISE-AI criteria (Max: {config['max_points']} points):

            SCORING COMPONENTS:
            1. Cohort size (1.5 points): Reported
            2. Summary statistics (1.5 points): Provided
            3. Ground truth incidence (1 point): Reported

            PAPER TEXT EXCERPT:
            {text[:25000]}
            
            Respond ONLY with valid JSON:
            {{
                "score": 3.0,
                "feedback": "assessment of cohort characteristics",
                "component_scores": {{
                    "cohort_size": 1.5,
                    "summary_statistics": 1.5,
                    "ground_truth_incidence": 0.0
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'model_specification': f"""
            Evaluate the MODEL SPECIFICATION using APPRAISE-AI criteria (Max: {config['max_points']} points):

            SCORING COMPONENTS:
            1. Final model type (1 point): Reported
            2. Final features (1 point): Reported
            3. Final hyperparameters (1 point): Reported

            PAPER TEXT EXCERPT:
            {text[:25000]}
            
            Respond ONLY with valid JSON:
            {{
                "score": 2.0,
                "feedback": "assessment of model specification",
                "component_scores": {{
                    "final_model_type": 1.0,
                    "final_features": 1.0,
                    "final_hyperparameters": 0.0
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'model_evaluation': f"""
            Evaluate the MODEL EVALUATION using APPRAISE-AI criteria (Max: {config['max_points']} points):

            SCORING COMPONENTS:
            1. Discrimination measures (2 points): Reported
            2. Clinical relevance (1 point): Justified
            3. Calibration measures (2 points): Reported

            PAPER TEXT EXCERPT:
            {text[:25000]}
            
            Respond ONLY with valid JSON:
            {{
                "score": 4.0,
                "feedback": "assessment of model evaluation",
                "component_scores": {{
                    "discrimination_measures": 2.0,
                    "clinical_relevance": 1.0,
                    "calibration_measures": 1.0
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'clinical_utility': f"""
            Evaluate the CLINICAL UTILITY using APPRAISE-AI criteria (Max: {config['max_points']} points):

            SCORING COMPONENTS:
            1. Utility measures (5 points): Reported

            PAPER TEXT EXCERPT:
            {text[:25000]}
            
            Respond ONLY with valid JSON:
            {{
                "score": 3.0,
                "feedback": "assessment of clinical utility",
                "component_scores": {{
                    "utility_measures": 3.0
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'bias_assessment': f"""
            Evaluate the BIAS ASSESSMENT using APPRAISE-AI criteria (Max: {config['max_points']} points):

            SCORING COMPONENTS:
            1. Patient subgroups (3 points): Analysis
            2. Task subgroups (3 points): Analysis

            PAPER TEXT EXCERPT:
            {text[:25000]}
            
            Respond ONLY with valid JSON:
            {{
                "score": 4.0,
                "feedback": "assessment of bias assessment",
                "component_scores": {{
                    "patient_subgroups": 2.0,
                    "task_subgroups": 2.0
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'error_analysis': f"""
            Evaluate the ERROR ANALYSIS using APPRAISE-AI criteria (Max: {config['max_points']} points):

            SCORING COMPONENTS:
            1. Predictive errors (2 points): Analysis
            2. Surprise errors (2 points): Analysis

            PAPER TEXT EXCERPT:
            {text[:25000]}
            
            Respond ONLY with valid JSON:
            {{
                "score": 3.0,
                "feedback": "assessment of error analysis",
                "component_scores": {{
                    "predictive_errors": 1.5,
                    "surprise_errors": 1.5
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """,
            
            'critical_analysis': f"""
            Evaluate the CRITICAL ANALYSIS using APPRAISE-AI criteria (Max: {config['max_points']} points):

            SCORING COMPONENTS:
            1. Interpretation (3 points): Presented
            2. Limitations (2 points): Discussed

            PAPER TEXT EXCERPT:
            {text[:25000]}
            
            Respond ONLY with valid JSON:
            {{
                "score": 4.0,
                "feedback": "assessment of critical analysis",
                "component_scores": {{
                    "interpretation": 3.0,
                    "limitations": 1.0
                }},
                "strengths": ["strength"],
                "weaknesses": ["weakness"],
                "suggestions": ["suggestion"]
            }}
            """
        }

        try:
            prompt = prompts.get(criterion, prompts['title_identification'])
            response = self.model.generate_content(prompt)
            
            # Extract and parse JSON response
            json_text = self._extract_json_from_response(response.text)
            
            try:
                result = json.loads(json_text)
            except json.JSONDecodeError as e:
                logger.error(f"JSON decode error for {criterion}: {str(e)}. Response: {json_text[:200]}")
                result = {
                    "score": 0,
                    "feedback": f"JSON parsing failed: {str(e)}",
                    "component_scores": {},
                    "strengths": [],
                    "weaknesses": ["JSON parsing error"],
                    "suggestions": ["Retry scoring"]
                }
            
            # Validate and fix result structure
            if not isinstance(result, dict):
                logger.error(f"Result is not a dictionary for {criterion}: {type(result)}")
                result = {
                    "score": 0,
                    "feedback": f"Invalid result type: {type(result)}",
                    "component_scores": {},
                    "strengths": [],
                    "weaknesses": ["Invalid result structure"],
                    "suggestions": ["Retry scoring"]
                }
            
            # Validate score range
            max_score = config['max_points']
            score = result.get('score', 0)
            
            # Ensure score is numeric
            try:
                score = float(score)
                score = max(0, min(max_score, score))
            except (ValueError, TypeError):
                logger.warning(f"Invalid score value for {criterion}: {score}")
                score = 0
            
            result['score'] = score
            
            # Ensure all required fields exist with proper types
            if not isinstance(result.get('feedback'), str):
                result['feedback'] = f"Assessment for {criterion}"
            
            if not isinstance(result.get('component_scores'), dict):
                result['component_scores'] = {}
            
            if not isinstance(result.get('strengths'), list):
                result['strengths'] = []
            
            if not isinstance(result.get('weaknesses'), list):
                result['weaknesses'] = []
            
            if not isinstance(result.get('suggestions'), list):
                result['suggestions'] = []
            
            return result
            
        except Exception as e:
            logger.error(f"Error scoring APPRAISE-AI criterion {criterion}: {str(e)}")
            return {
                "score": 0,
                "feedback": f"Error occurred during scoring: {str(e)}",
                "component_scores": {},
                "strengths": [],
                "weaknesses": ["Scoring system error"],
                "suggestions": ["Please retry scoring"]
            }
    
    async def _analyze_paper_structure(self, text: str) -> Dict[str, Any]:
        """Analyze paper structure for AI research context"""
        
        structure_prompt = f"""
        Analyze this AI research paper and provide structured assessment:

        PAPER TEXT:
        {text[:20000]}...

        Provide JSON response:
        {{
            "paper_type": "empirical/theoretical/review/case_study",
            "research_domain": "specific AI/ML field",
            "main_contribution": "brief contribution summary",
            "methodology_type": "experimental/computational/simulation",
            "technical_approach": "brief method description",
            "dataset_info": "dataset information",
            "performance_metrics": "key metrics reported",
            "algorithms_used": ["algorithm1", "algorithm2"],
            "evaluation_methods": ["cross_validation", "holdout"],
            "has_clinical_application": true/false,
            "target_population": "study population description",
            "ai_terminology_used": ["machine learning", "deep learning"],
            "novelty_level": "high/medium/low",
            "technical_soundness": "high/medium/low"
        }}
        """
        
        try:
            response = self.model.generate_content(structure_prompt)
            json_text = self._extract_json_from_response(response.text)
            return json.loads(json_text)
        except Exception as e:
            logger.warning(f"Error analyzing paper structure: {str(e)}")
            return {
                "paper_type": "empirical",
                "research_domain": "machine learning",
                "main_contribution": "AI model development",
                "methodology_type": "experimental",
                "technical_approach": "machine learning classification",
                "dataset_info": "medical dataset",
                "performance_metrics": "accuracy, precision, recall",
                "algorithms_used": ["machine learning"],
                "evaluation_methods": ["cross_validation"],
                "has_clinical_application": True,
                "target_population": "medical patients",
                "ai_terminology_used": ["machine learning"],
                "novelty_level": "medium",
                "technical_soundness": "medium"
            }
    
    async def _generate_appraise_ai_assessment(self, text: str, scores: Dict, total_points: float, 
                                               percentage_score: float, quality_rating: str) -> str:
        """Generate overall APPRAISE-AI assessment"""
        
        assessment_prompt = f"""
        Generate an APPRAISE-AI assessment based on these scores:

        APPRAISE-AI SCORES:
        - Title Identification: {scores.get('title_identification', 0)}/1
        - Background: {scores.get('background', 0)}/1  
        - Objectives: {scores.get('objectives', 0)}/1
        - Data Source: {scores.get('data_source', 0)}/8
        - Eligibility Criteria: {scores.get('eligibility_criteria', 0)}/3
        - Ground Truth: {scores.get('ground_truth', 0)}/6
        - Data Preparation: {scores.get('data_preparation', 0)}/7
        - Data Splitting: {scores.get('data_splitting', 0)}/7

        TOTAL SCORE: {total_points}/34 ({percentage_score:.1f}%)
        QUALITY RATING: {quality_rating}

        Provide a comprehensive assessment focusing on:
        1. APPRAISE-AI strengths and methodological rigor
        2. Key areas needing improvement for AI study quality
        3. Clinical applicability and AI model validity
        4. Specific recommendations for enhancing study design
        """
        
        try:
            response = self.model.generate_content(assessment_prompt)
            return response.text.strip()
        except Exception as e:
            logger.error(f"Error generating APPRAISE-AI assessment: {str(e)}")
            return f"APPRAISE-AI Assessment: This AI study scored {total_points}/34 points ({percentage_score:.1f}%) " \
                   f"indicating {quality_rating.lower()} quality. The study would benefit from addressing " \
                   f"methodological gaps in AI model development and validation protocols."
    
    def _get_quality_rating(self, percentage_score: float) -> str:
        """Get quality rating based on APPRAISE-AI percentage score"""
        if percentage_score >= 85:
            return "Excellent"
        elif percentage_score >= 70:
            return "Good"
        elif percentage_score >= 55:
            return "Moderate"
        elif percentage_score >= 40:
            return "Poor"
        else:
            return "Very Poor"
    
    def _extract_json_from_response(self, response_text: str) -> str:
        """Extract JSON from LLM response"""
        try:
            clean_text = response_text.strip()
            
            # Find JSON content between braces
            brace_count = 0
            start_idx = -1
            end_idx = -1
            
            for i, char in enumerate(clean_text):
                if char == '{':
                    if start_idx == -1:
                        start_idx = i
                    brace_count += 1
                elif char == '}':
                    brace_count -= 1
                    if brace_count == 0 and start_idx != -1:
                        end_idx = i
                        break
            
            if start_idx != -1 and end_idx != -1:
                json_text = clean_text[start_idx:end_idx + 1]
                # Validate JSON
                json.loads(json_text)
                return json_text
            else:
                # Create fallback JSON structure
                logger.warning(f"Could not extract valid JSON from response: {clean_text[:200]}...")
                return '{"score": 0, "feedback": "Could not parse response", "component_scores": {}, "strengths": [], "weaknesses": ["Response parsing failed"], "suggestions": ["Retry scoring"]}'
                
        except Exception as e:
            logger.error(f"JSON extraction error: {str(e)}")
            return '{"score": 0, "feedback": "JSON parsing error", "component_scores": {}, "strengths": [], "weaknesses": ["JSON parsing failed"], "suggestions": ["Check response format"]}'
    
    def get_appraise_ai_criteria(self) -> Dict[str, Any]:
        """Get APPRAISE-AI criteria configuration"""
        return {
            "criteria": self.appraise_ai_criteria,
            "total_possible_points": sum(config['max_points'] for config in self.appraise_ai_criteria.values()),
            "quality_thresholds": {
                "Excellent": "≥85%",
                "Good": "70-84%", 
                "Moderate": "55-69%",
                "Poor": "40-54%",
                "Very Poor": "<40%"
            },
            "description": "APPRAISE-AI is a tool for evaluating the quality of artificial intelligence studies in healthcare"
        }
    
    # Legacy method for backward compatibility
    async def score_paper(self, text: str, filename: str) -> Dict[str, Any]:
        """Legacy scoring method - redirects to APPRAISE-AI scoring"""
        return await self.score_paper_appraise_ai(text, filename)
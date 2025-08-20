# ExcelService.py
import pandas as pd
import logging
from typing import List, Dict, Any
from datetime import datetime
import os
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows

logger = logging.getLogger(__name__)

class ExcelService:
    """Service for creating APPRAISE-AI Excel reports"""
    
    def __init__(self):
        self.appraise_ai_criteria = {
            'title_identification': 'Title Identification',
            'background': 'Background',
            'objectives': 'Objectives', 
            'data_source': 'Data Source',
            'eligibility_criteria': 'Eligibility Criteria',
            'ground_truth': 'Ground Truth',
            'data_preparation': 'Data Preparation',
            'data_splitting': 'Data Splitting',
            'sample_size': 'Sample Size',
            'baseline_comparison': 'Baseline Comparison',
            'model_description': 'Model Description',
            'hyperparameter_tuning': 'Hyperparameter Tuning',
            'cohort_characteristics': 'Cohort Characteristics',
            'model_specification': 'Model Specification',
            'model_evaluation': 'Model Evaluation',
            'clinical_utility': 'Clinical Utility',
            'bias_assessment': 'Bias Assessment',
            'error_analysis': 'Error Analysis',
            'critical_analysis': 'Critical Analysis'
        }
    
    def create_appraise_ai_excel(self, scoring_results: List[Dict[str, Any]], output_path: str):
        """Create comprehensive APPRAISE-AI Excel file matching the official format"""
        try:
            logger.info(f"Creating APPRAISE-AI Excel file with {len(scoring_results)} paper results")
            
            # Clean and validate results
            cleaned_results = self._clean_scoring_results(scoring_results)
            
            # Create Excel workbook
            wb = Workbook()
            
            # Remove default sheet
            wb.remove(wb.active)
            
            # Create the main APPRAISE-AI scoring sheet
            self._create_detailed_appraise_ai_scoring_sheet(wb, cleaned_results)
            
            # Create summary sheet
            self._create_summary_sheet(wb, cleaned_results)
            
            # Create individual detailed sheets for each paper
            for i, result in enumerate(cleaned_results):
                sheet_name = self._create_safe_sheet_name(result.get('filename', f'Paper_{i+1}'))
                self._create_individual_paper_sheet(wb, result, sheet_name)
            
            # Create criteria explanation sheet
            self._create_appraise_ai_criteria_sheet(wb)
            
            # If multiple papers, create comparison sheet
            if len(cleaned_results) > 1:
                self._create_comparison_sheet(wb, cleaned_results)
            
            # Save workbook
            wb.save(output_path)
            logger.info(f"APPRAISE-AI Excel file created successfully at {output_path}")
            
        except Exception as e:
            logger.error(f"Error creating APPRAISE-AI Excel file: {str(e)}")
            raise

    def _create_detailed_appraise_ai_scoring_sheet(self, wb: Workbook, results: List[Dict[str, Any]]):
        """Create the main detailed APPRAISE-AI scoring sheet matching the official format"""
        ws = wb.create_sheet("APPRAISE-AI Detailed Scoring")
        
        # Define the complete APPRAISE-AI structure
        appraise_ai_structure = [
            ["", "Type of AI study"] + [result.get('paper_analysis', {}).get('paper_type', 'Classification') for result in results] + 
            ["", "", "", "Mean score per APPRAISE-AI item", "Standard deviation per APPRAISE-AI item", "Median score per APPRAISE-AI item"],
            
            # Paper titles
            ["", "Article title"] + [result.get('filename', f'Paper {i+1}') for i, result in enumerate(results)] + ["", "", "", "", "", ""],
            
            # DOI links (placeholder)
            ["", "DOI link"] + ["https://doi.org/example" for _ in results] + ["", "", "", "", "", ""],
            
            # Title section
            ["Title", "", "", "", "", "", "", "", "", "", ""],
            ["1", "Identify the report as an AI application to a specific clinical question. [Max score 1]"] + 
            [result.get('appraise_ai_scores', {}).get('title_identification', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('title_identification', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('title_identification', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('title_identification', 0) for r in results])],
            
            ["i", "The words artificial intelligence, AI, machine learning, deep learning, or other terminology related to artificial intelligence are reported in the title"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('title_identification', {}).get('component_scores', {}).get('ai_terminology', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "The outcome of interest predicted by the AI model is reported in the title"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('title_identification', {}).get('component_scores', {}).get('outcome_stated', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iii", "The target population in which the AI model will be used is reported in the title"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('title_identification', {}).get('component_scores', {}).get('target_population', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            # Introduction section
            ["Introduction", "", "", "", "", "", "", "", "", "", ""],
            ["2", "Background: Describe the clinical problem and rationale for developing AI models. Review existing relevant literature exploring AI models for the problem being addressed. [Max score 1]"] + 
            [result.get('appraise_ai_scores', {}).get('background', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('background', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('background', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('background', 0) for r in results])],
            
            ["i", "The clinical context and rationale for developing/updating an AI model(s) to address the clinical problem are presented"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('background', {}).get('component_scores', {}).get('clinical_context', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "A synthesis of existing AI models that predict the same outcome is provided. If there are no existing models, this should be stated"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('background', {}).get('component_scores', {}).get('literature_synthesis', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["3", "Objective and Problem: Clearly state what the proposed AI model(s) aims to address with respect to the study population and outcome. [Max score 1]"] + 
            [result.get('appraise_ai_scores', {}).get('objectives', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('objectives', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('objectives', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('objectives', 0) for r in results])],
            
            ["i", "The objectives are presented"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('objectives', {}).get('component_scores', {}).get('objectives_clarity', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "The target population and outcome of interest are stated"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('objectives', {}).get('component_scores', {}).get('target_population_defined', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            # Methods section
            ["Methods", "", "", "", "", "", "", "", "", "", ""],
            ["4", "Source of Data: Describe how the dataset was obtained (e.g., single/multi-center, local/national database, etc.), and study period. If relevant, the diversity of the dataset is also described (e.g., inclusion of community hospitals, low/middle income populations, and institutions from other countries). [Max score 8]"] + 
            [result.get('appraise_ai_scores', {}).get('data_source', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('data_source', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('data_source', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('data_source', 0) for r in results])],
            
            ["i", "How many institutions were included in the dataset?"] + 
            ["Multiple institutions" for _ in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "Was the study period (start and end dates) reported?"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('data_source', {}).get('component_scores', {}).get('study_period', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iii", "Was the length of follow-up reported, if applicable?"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('data_source', {}).get('component_scores', {}).get('follow_up', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iv", "What was the setting(s) of the institutions included in the data? If not reported or unknown, select No. Academic institutions"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('data_source', {}).get('component_scores', {}).get('setting_diversity', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["", "Institutions from multiple (> 1) countries"] + 
            ["Y" for _ in results] + 
            ["", "", "", "", "", ""],
            
            ["", "Community-based or rural hospital(s)"] + 
            ["N" for _ in results] + 
            ["", "", "", "", "", ""],
            
            ["", "Low/middle income patient populations"] + 
            ["N" for _ in results] + 
            ["", "", "", "", "", ""],
            
            ["5", "Eligibility criteria: Specify all criteria for inclusion/exclusion of patients and features. Provide appropriate details (e.g., adults, age > 18) and rationale. [Max score 3]"] + 
            [result.get('appraise_ai_scores', {}).get('eligibility_criteria', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('eligibility_criteria', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('eligibility_criteria', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('eligibility_criteria', 0) for r in results])],
            
            ["i", "Inclusion criteria are provided"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('eligibility_criteria', {}).get('component_scores', {}).get('inclusion_criteria', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "Exclusion criteria are provided"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('eligibility_criteria', {}).get('component_scores', {}).get('exclusion_criteria', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iii", "Details and rationale for criteria are provided"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('eligibility_criteria', {}).get('component_scores', {}).get('details_rationale', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["6", "Ground truth: Define the ground truth of interest. Describe how it was collected (e.g., manual annotation by experts) and encoded (e.g., binary, categorical, dichotomized continuous, continuous variable, etc.). [Max score 6]"] + 
            [result.get('appraise_ai_scores', {}).get('ground_truth', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('ground_truth', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('ground_truth', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('ground_truth', 0) for r in results])],
            
            ["i", "Ground truth of interest is clearly defined For unsupervised learning, describe what measure(s) will be used to correlate with the clusters (e.g., correlating disease-specific features with overall survival)"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('ground_truth', {}).get('component_scores', {}).get('ground_truth_defined', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "How was the ground truth determined?"] + 
            ["Multiple (>1), experts" for _ in results] + 
            ["", "", "", "", "", ""],
            
            ["7", "Data abstraction, cleaning, preparation: Describe the methods used to develop the final dataset, with consideration of feature abstraction, handling of missing data, feature engineering, and removal of features. [Max score 7]"] + 
            [result.get('appraise_ai_scores', {}).get('data_preparation', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('data_preparation', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('data_preparation', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('data_preparation', 0) for r in results])],
            
            ["i", "Rationale provided for choice of candidate features (e.g., based on prior research, clinical relevance, available data, etc.)"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('data_preparation', {}).get('component_scores', {}).get('feature_rationale', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "Time-windows for abstracted features are specified (e.g., chest x-rays used to predict hospital-acquired pneumonia must be taken at least 6 hours prior to the diagnosis, vital signs recorded within the past 12 hours will be used to predict sepsis)"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('data_preparation', {}).get('component_scores', {}).get('time_windows', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iii", "How was missing data handled? If there is no missing data, it should be clearly stated that there is no missing data, select Not applicable. If it is unclear whether there is missing data or how it was handled, select Not reported"] + 
            [result.get('detailed_feedback', {}).get('data_preparation', {}).get('component_scores', {}).get('missing_data', 'Not reported') for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iv", "Transformation/Augmentation: Details provided for how data was altered in a uniform and easily reversible manner to change representation (e.g., normalization, log-transformation, one-hot encoding, image rotation, image translation, adjusting image contrast) If not performed, it should be clearly stated that it was not performed, select Not applicable. If it is unclear whether it was performed or not explicitly stated, select No"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('data_preparation', {}).get('component_scores', {}).get('transformations', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["", "Modification/Cleaning: Details provided for how data was altered in a non-uniform manner (e.g., image cropping, outlier removal). If not performed, it should be clearly stated that it was not performed, select Not applicable. If it is unclear whether it was performed or not explicitly stated, select No"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('data_preparation', {}).get('component_scores', {}).get('modification', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["v", "Outline any methods used to remove features (e.g., clinical judgement, principal component analysis, recursive feature elimination, correlation, or ablation analysis), if applicable If not performed, it should be clearly stated that it was not performed, select Not applicable. If it is unclear whether it was performed or not explicitly stated, select No."] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('data_preparation', {}).get('component_scores', {}).get('feature_selection', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["8", "Data splitting: Specify how the data was divided into the training, validation, and testing cohorts. [Max score 7]"] + 
            [result.get('appraise_ai_scores', {}).get('data_splitting', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('data_splitting', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('data_splitting', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('data_splitting', 0) for r in results])],
            
            ["i", "What was the method of data splitting used?"] + 
            [result.get('detailed_feedback', {}).get('data_splitting', {}).get('component_scores', {}).get('splitting_method', 'Not reported') for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "What was the method used to evaluate model generalizability"] + 
            [result.get('detailed_feedback', {}).get('data_splitting', {}).get('component_scores', {}).get('generalizability_evaluation', 'Internal validation') for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iii", "Were there any concerns of data leakage (i.e., data preprocessing performed prior to data splitting, training and testing on the same data)?"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('data_splitting', {}).get('component_scores', {}).get('data_leakage_prevention', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["9", "Sample size calculation: Provide rationale for sample size required for model development (e.g., based on power calculation). [Max score 5]"] + 
            [result.get('appraise_ai_scores', {}).get('sample_size', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('sample_size', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('sample_size', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('sample_size', 0) for r in results])],
            
            ["i", "Minimum sample size required reported"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('sample_size', {}).get('component_scores', {}).get('sample_size_reported', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "Minimum number of events required reported"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('sample_size', {}).get('component_scores', {}).get('events_reported', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iii", "Details provided for sample size calculation (e.g. assumptions for event rates, target performance, power, significance level). Can be provided in supplementary material"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('sample_size', {}).get('component_scores', {}).get('calculation_details', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["10", "Baseline: Describe the baseline model that will serve as a comparison for the AI model(s). [Max score 8]"] + 
            [result.get('appraise_ai_scores', {}).get('baseline_comparison', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('baseline_comparison', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('baseline_comparison', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('baseline_comparison', 0) for r in results])],
            
            ["i", "Existing model from prior literature used for comparison"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('baseline_comparison', {}).get('component_scores', {}).get('existing_model', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "Regression model using same features in AI model used for comparison"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('baseline_comparison', {}).get('component_scores', {}).get('regression_model', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iii", "Domain expert (e.g., clinician judgement) or current standard of care (gold standard) used for comparison"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('baseline_comparison', {}).get('component_scores', {}).get('expert_comparison', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["11", "Model description: Describe the AI model(s) and software version(s) investigated. [Max score 2]"] + 
            [result.get('appraise_ai_scores', {}).get('model_description', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('model_description', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('model_description', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('model_description', 0) for r in results])],
            
            ["i", "Type of AI model(s) reported (e.g., random forest, support vector machine, convolutional neural network)"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('model_description', {}).get('component_scores', {}).get('model_type', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "Software version(s) reported (e.g., scikit-learn 1.1.2)"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('model_description', {}).get('component_scores', {}).get('software_version', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["12", "Hyperparameter tuning: Specify all model hyperparameters that were optimized, the search space for hyperparameter tuning, and evaluation metric(s) used to optimize parameters. Details can be included in Supplementary Material. [Max score 5]"] + 
            [result.get('appraise_ai_scores', {}).get('hyperparameter_tuning', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('hyperparameter_tuning', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('hyperparameter_tuning', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('hyperparameter_tuning', 0) for r in results])],
            
            ["i", "Hyperparameters that are tuned are listed (e.g., number of trees, max depth, number of neurons)"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('hyperparameter_tuning', {}).get('component_scores', {}).get('hyperparameters_listed', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "Optimization metric is specified (e.g., accuracy, AUROC, etc.)"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('hyperparameter_tuning', {}).get('component_scores', {}).get('optimization_metric', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iii", "Hyperparameter search strategy is described (e.g., random-, grid-search, etc.)"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('hyperparameter_tuning', {}).get('component_scores', {}).get('search_strategy', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iv", "Search space for hyperparameters are provided"] + 
            [result.get('detailed_feedback', {}).get('hyperparameter_tuning', {}).get('component_scores', {}).get('search_space', 'Not reported') for result in results] + 
            ["", "", "", "", "", ""],
            
            ["Results", "", "", "", "", "", "", "", "", "", ""],
            ["13", "Cohort characteristics: Provide the total cohort size and summary statistics of the training, validation (if used), and testing cohorts, including incidence of the ground truth of interest. [Max score 4]"] + 
            [result.get('appraise_ai_scores', {}).get('cohort_characteristics', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('cohort_characteristics', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('cohort_characteristics', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('cohort_characteristics', 0) for r in results])],
            
            ["i", "Total cohort size, number of samples with missing data, and follow-up time (if applicable) are reported"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('cohort_characteristics', {}).get('component_scores', {}).get('cohort_size', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "Summary statistics of each cohort provided to show similarities and differences among cohorts"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('cohort_characteristics', {}).get('component_scores', {}).get('summary_statistics', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iii", "Incidence of ground truth(s) of interest is reported"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('cohort_characteristics', {}).get('component_scores', {}).get('ground_truth_incidence', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["14", "Model specification: Present the final AI model(s) and specify the final panel of features included and hyperparameters tuned. Final hyperparameters can be listed in Supplementary Material. [Max score 3]"] + 
            [result.get('appraise_ai_scores', {}).get('model_specification', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('model_specification', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('model_specification', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('model_specification', 0) for r in results])],
            
            ["i", "Type of AI model(s) is reported"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('model_specification', {}).get('component_scores', {}).get('final_model_type', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "Final set of features are reported"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('model_specification', {}).get('component_scores', {}).get('final_features', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iii", "Final set of hyperparameters are reported"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('model_specification', {}).get('component_scores', {}).get('final_hyperparameters', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["15", "Model evaluation: List the evaluation metrics used to assess performance and calibration, including the justification for selection. [Max score 5]"] + 
            [result.get('appraise_ai_scores', {}).get('model_evaluation', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('model_evaluation', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('model_evaluation', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('model_evaluation', 0) for r in results])],
            
            ["i", "Measure(s) for model discrimination is reported (e.g., AUROC, AUPRC, c-index, etc.) If multiple measures of discrimination are provided and at least one includes a measure of statistical significance, select Measure(s) with statistical significance"] + 
            [result.get('detailed_feedback', {}).get('model_evaluation', {}).get('component_scores', {}).get('discrimination_measures', 'Not reported') for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "Rationale provided for which metric is most clinically relevant for the problem at hand"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('model_evaluation', {}).get('component_scores', {}).get('clinical_relevance', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iii", "Measure(s) for model calibration is reported (e.g., calibration plots, calibration slope and intercept) If both calibration plot and statistical summary of calibration are provided, select Calibration plot"] + 
            [result.get('detailed_feedback', {}).get('model_evaluation', {}).get('component_scores', {}).get('calibration_measures', 'Not reported') for result in results] + 
            ["", "", "", "", "", ""],
            
            ["16", "Clinical utility assessment: Describe appropriate metrics for readers to understand the risk/benefit trade-offs of using the AI model at the specified decision threshold (e.g., decision curve analysis). [Max score 5]"] + 
            [result.get('appraise_ai_scores', {}).get('clinical_utility', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('clinical_utility', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('clinical_utility', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('clinical_utility', 0) for r in results])],
            
            ["i", "Measure(s) of clinical utility is reported If both sensitivity or specificity for a specified threshold and decision curve analysis are provided, select Decision curve analysis"] + 
            [result.get('detailed_feedback', {}).get('clinical_utility', {}).get('component_scores', {}).get('utility_measures', 'Not reported') for result in results] + 
            ["", "", "", "", "", ""],
            
            ["17", "Bias assessment: Compare evaluation metrics for the AI model(s) and reference standard when stratified by patient- and task-specific subgroups to identify subgroups that benefit, are not helped at all, or harmed by the models. Patient-specific subgroups may include age group, gender, ethnicity, or socioeconomic status. Task-specific subgroups are disease-specific and may include risk stratification (e.g., low-, intermediate-, and high-risk disease in prostate cancer), or subtyping (e.g., different bacteria in positive blood cultures). [Max score 6]"] + 
            [result.get('appraise_ai_scores', {}).get('bias_assessment', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('bias_assessment', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('bias_assessment', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('bias_assessment', 0) for r in results])],
            
            ["i", "Patient-specific: Performance (e.g., AUROC) is evaluated across at least one subgroup"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('bias_assessment', {}).get('component_scores', {}).get('patient_performance', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "Patient-specific: Clinical utility (e.g., sensitivity or specificity for a specified threshold) is evaluated across at least one subgroup"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('bias_assessment', {}).get('component_scores', {}).get('patient_utility', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iii", "Patient-specific: More than one subgroup is evaluated in either performance or clinical utility"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('bias_assessment', {}).get('component_scores', {}).get('patient_multiple', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iv", "Task-specific: Performance (e.g., AUROC) is evaluated across at least one subgroup"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('bias_assessment', {}).get('component_scores', {}).get('task_performance', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["v", "Task-specific: Clinical utility (e.g., sensitivity or specificity for a specified threshold) is evaluated across at least one subgroup"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('bias_assessment', {}).get('component_scores', {}).get('task_utility', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["vi", "Task-specific: More than one subgroup is evaluated in either model performance or clinical utility"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('bias_assessment', {}).get('component_scores', {}).get('task_multiple', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["18", "Error analysis: Analyze predictive errors to identify characteristics that are more prone to inaccurate predictions. Determine if there are any surprise errors (e.g., clearly inaccurate predictions based on clinical judgement). [Max score 4]"] + 
            [result.get('appraise_ai_scores', {}).get('error_analysis', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('error_analysis', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('error_analysis', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('error_analysis', 0) for r in results])],
            
            ["i", "Analysis of predictive errors is reported"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('error_analysis', {}).get('component_scores', {}).get('predictive_errors', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "Analysis of surprise errors is reported"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('error_analysis', {}).get('component_scores', {}).get('surprise_errors', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["19", "Model explanation: Describe methods used to explain AI models (e.g., SHAP, LIME, Grad-CAM) [Not scored]"] + 
            [result.get('appraise_ai_scores', {}).get('model_explanation', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('model_explanation', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('model_explanation', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('model_explanation', 0) for r in results])],
            
            ["i", "Model explanations are provided"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('model_explanation', {}).get('component_scores', {}).get('explanations_provided', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["Discussion", "", "", "", "", "", "", "", "", "", ""],
            ["20", "Critical analysis: Describe main findings and limitations of the study. [Max score 5]"] + 
            [result.get('appraise_ai_scores', {}).get('critical_analysis', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('critical_analysis', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('critical_analysis', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('critical_analysis', 0) for r in results])],
            
            ["i", "An overall interpretation of the results is presented, which may include: - New predictors of the ground truth of interest discovered using AI - Strengths of the AI model(s) compared to current models in the literature - Why the AI model(s) performed better/worse than what is currently available? - (Optional) If feature importance rankings were used, describe whether they were aligned with clinical intuition and known prognostic factors"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('critical_analysis', {}).get('component_scores', {}).get('interpretation', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["21", "Implementation into clinical practice: Describe how the AI model(s) can be applied to clinical practice, with respect to the potential to improve patient care, clinical decision-making, and/or efficiency. [Max score 1]"] + 
            [result.get('appraise_ai_scores', {}).get('implementation', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('implementation', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('implementation', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('implementation', 0) for r in results])],
            
            ["i", "Potential application(s) to clinical practice and future directions are discussed"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('implementation', {}).get('component_scores', {}).get('potential_applications', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["22", "Limitations: Discuss the limitations of the AI model(s), with consideration of the data, features, model(s), and/or biases. [Max score 2]"] + 
            [result.get('appraise_ai_scores', {}).get('limitations', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('limitations', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('limitations', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('limitations', 0) for r in results])],
            
            ["i", "Limitations are discussed"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('limitations', {}).get('component_scores', {}).get('limitations_discussed', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["Other Information", "", "", "", "", "", "", "", "", "", ""],
            ["23", "Disclosures: Disclose all financial relationships, sources of funding, and potential conflicts of interest. [Max score 1]"] + 
            [result.get('appraise_ai_scores', {}).get('disclosures', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('disclosures', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('disclosures', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('disclosures', 0) for r in results])],
            
            ["i", "All relevant disclosures are reported"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('disclosures', {}).get('component_scores', {}).get('disclosures_reported', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["24", "Transparency: Share the data, data dictionary, source code, or release an application that runs the code. [Max score 10]"] + 
            [result.get('appraise_ai_scores', {}).get('transparency', 0) for result in results] + 
            ["", "", "", self._calculate_mean([r.get('appraise_ai_scores', {}).get('transparency', 0) for r in results]),
             self._calculate_std([r.get('appraise_ai_scores', {}).get('transparency', 0) for r in results]),
             self._calculate_median([r.get('appraise_ai_scores', {}).get('transparency', 0) for r in results])],
            
            ["i", "Data dictionary: A description is provided for all features and ground truth, with consideration of the following: - Data type (i.e., categorical or numerical) - Method of collection or measurement (e.g., serum hemoglobin in g/dL) - Range of values (e.g., yes or no, 0.5-250 g/dL)"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('transparency', {}).get('component_scores', {}).get('data_dictionary', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["ii", "Data availability: How can other researchers access the data used in the study? Data availability needs to be explicitly stated to receive points"] + 
            [result.get('detailed_feedback', {}).get('transparency', {}).get('component_scores', {}).get('data_availability', 'Not available/not reported') for result in results] + 
            ["", "", "", "", "", ""],
            
            ["iii", "Model availability: How can other researchers access the model(s) used in the study? Nomogram/scoring system/website available to use model for single predictions"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('transparency', {}).get('component_scores', {}).get('model_availability_nomogram', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["", "Trained model available to generate prediction in bulk (i.e., from a dataset)"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('transparency', {}).get('component_scores', {}).get('trained_model_bulk', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["", "Complete source code available"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('transparency', {}).get('component_scores', {}).get('complete_source_code', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["", "Executable end-to-end (e.g., dependency file, documentation on how to run the code) available"] + 
            [self._get_y_n_from_score(result.get('detailed_feedback', {}).get('transparency', {}).get('component_scores', {}).get('executable_end_to_end', 0)) for result in results] + 
            ["", "", "", "", "", ""],
            
            ["", "", "", "", "", "", "", "", "", "", ""],
            
            ["", "", "", "", "", "", "Mean", "Standard Deviation", "Median"],
            ["", "Overall APPRAISE-AI score (out of 100)"] + 
            [result.get('percentage_score', 0) for result in results] + 
            ["", "", "", "Overall APPRAISE-AI score (out of 100)", self._calculate_mean([r.get('percentage_score', 0) for r in results]), self._calculate_std([r.get('percentage_score', 0) for r in results]), self._calculate_median([r.get('percentage_score', 0) for r in results])],
            
            ["", "Quality based on overall APPRAISE-AI score"] + 
            [result.get('quality_rating', 'Very low') for result in results] + 
            ["", "", "", "Quality based on overall APPRAISE-AI score", self._get_most_common_quality([r.get('quality_rating', 'Very low') for r in results]), "", self._get_most_common_quality([r.get('quality_rating', 'Very low') for r in results])],
            
            ["", "Clinical Relevance (out of 4)"] + 
            [result.get('domain_scores', {}).get('clinical_relevance', 0) for result in results] + 
            ["", "", "", "Clinical Relevance (out of 4)", self._calculate_mean([r.get('domain_scores', {}).get('clinical_relevance', 0) for r in results]), self._calculate_std([r.get('domain_scores', {}).get('clinical_relevance', 0) for r in results]), self._calculate_median([r.get('domain_scores', {}).get('clinical_relevance', 0) for r in results])],
            
            ["", "Data Quality (out of 24)"] + 
            [result.get('domain_scores', {}).get('data_quality', 0) for result in results] + 
            ["", "", "", "Data Quality (out of 24)", self._calculate_mean([r.get('domain_scores', {}).get('data_quality', 0) for r in results]), self._calculate_std([r.get('domain_scores', {}).get('data_quality', 0) for r in results]), self._calculate_median([r.get('domain_scores', {}).get('data_quality', 0) for r in results])],
            
            ["", "Methodological Conduct (out of 20)"] + 
            [result.get('domain_scores', {}).get('methodological_conduct', 0) for result in results] + 
            ["", "", "", "Methodological Conduct (out of 20)", self._calculate_mean([r.get('domain_scores', {}).get('methodological_conduct', 0) for r in results]), self._calculate_std([r.get('domain_scores', {}).get('methodological_conduct', 0) for r in results]), self._calculate_median([r.get('domain_scores', {}).get('methodological_conduct', 0) for r in results])],
            
            ["", "Robustness of Results (out of 20)"] + 
            [result.get('domain_scores', {}).get('robustness_of_results', 0) for result in results] + 
            ["", "", "", "Robustness of Results (out of 20)", self._calculate_mean([r.get('domain_scores', {}).get('robustness_of_results', 0) for r in results]), self._calculate_std([r.get('domain_scores', {}).get('robustness_of_results', 0) for r in results]), self._calculate_median([r.get('domain_scores', {}).get('robustness_of_results', 0) for r in results])],
            
            ["", "Reporting Quality (out of 12)"] + 
            [result.get('domain_scores', {}).get('reporting_quality', 0) for result in results] + 
            ["", "", "", "Reporting Quality (out of 12)", self._calculate_mean([r.get('domain_scores', {}).get('reporting_quality', 0) for r in results]), self._calculate_std([r.get('domain_scores', {}).get('reporting_quality', 0) for r in results]), self._calculate_median([r.get('domain_scores', {}).get('reporting_quality', 0) for r in results])],
            
            ["", "Reproducibility (out of 20)"] + 
            [result.get('domain_scores', {}).get('reproducibility', 0) for result in results] + 
            ["", "", "", "Reproducibility (out of 20)", self._calculate_mean([r.get('domain_scores', {}).get('reproducibility', 0) for r in results]), self._calculate_std([r.get('domain_scores', {}).get('reproducibility', 0) for r in results]), self._calculate_median([r.get('domain_scores', {}).get('reproducibility', 0) for r in results])],
        ]
        
        # Add all rows to the worksheet
        for row_idx, row_data in enumerate(appraise_ai_structure, 1):
            for col_idx, value in enumerate(row_data, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                
                # Format section headers
                if row_data[0] in ["Title", "Introduction", "Methods", "Results", "Discussion", "Other Information"]:
                    cell.font = Font(bold=True, size=12)
                    cell.fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
                
                # Format numbered criteria
                elif str(row_data[0]).isdigit():
                    cell.font = Font(bold=True)
                    cell.fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
        
        # Auto-adjust column widths
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if cell.value and len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 80)
            ws.column_dimensions[column_letter].width = adjusted_width
    
    def _calculate_mean(self, values: List[float]) -> float:
        """Calculate mean of numeric values"""
        numeric_values = [float(v) for v in values if v is not None]
        return sum(numeric_values) / len(numeric_values) if numeric_values else 0
    
    def _calculate_std(self, values: List[float]) -> float:
        """Calculate standard deviation of numeric values"""
        import math
        numeric_values = [float(v) for v in values if v is not None]
        if len(numeric_values) < 2:
            return 0
        mean = sum(numeric_values) / len(numeric_values)
        variance = sum((x - mean) ** 2 for x in numeric_values) / len(numeric_values)
        return math.sqrt(variance)
    
    def _calculate_median(self, values: List[float]) -> float:
        """Calculate median of numeric values"""
        numeric_values = sorted([float(v) for v in values if v is not None])
        n = len(numeric_values)
        if n == 0:
            return 0
        elif n % 2 == 0:
            return (numeric_values[n//2 - 1] + numeric_values[n//2]) / 2
        else:
            return numeric_values[n//2]
    
    def _get_y_n_from_score(self, score: float) -> str:
        """Convert numeric score to Y/N"""
        try:
            return "Y" if float(score) > 0.5 else "N"
        except (ValueError, TypeError):
            return "N"
    
    def _get_most_common_quality(self, qualities: List[str]) -> str:
        """Get most common quality rating"""
        if not qualities:
            return "Unknown"
        return max(set(qualities), key=qualities.count)
    
    def _clean_scoring_results(self, results: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        """Clean and validate scoring results"""
        cleaned_results = []
        
        for i, result in enumerate(results):
            try:
                if not isinstance(result, dict):
                    logger.error(f"Result {i} is not a dictionary: {type(result)}")
                    # Create default structure
                    cleaned_result = {
                        'filename': f'Unknown_Paper_{i+1}',
                        'total_score': 0,
                        'percentage_score': 0,
                        'quality_rating': 'Very Poor',
                        'appraise_ai_scores': {},
                        'detailed_feedback': {},
                        'paper_analysis': {},
                        'overall_assessment': 'Invalid result format',
                        'processed_at': datetime.now().isoformat(),
                        'max_possible_score': 34
                    }
                else:
                    # Safely extract values with type checking
                    def safe_get(data, key, default, expected_type):
                        value = data.get(key, default)
                        if not isinstance(value, expected_type):
                            logger.warning(f"Invalid type for {key}: expected {expected_type}, got {type(value)}")
                            return default
                        return value
                    
                    # Ensure required fields exist with proper types
                    cleaned_result = {
                        'filename': safe_get(result, 'filename', f'Unknown_Paper_{i+1}', str),
                        'total_score': safe_get(result, 'total_score', 0.0, (int, float)),
                        'percentage_score': safe_get(result, 'percentage_score', 0.0, (int, float)),
                        'quality_rating': safe_get(result, 'quality_rating', 'Very Poor', str),
                        'appraise_ai_scores': safe_get(result, 'appraise_ai_scores', {}, dict),
                        'detailed_feedback': safe_get(result, 'detailed_feedback', {}, dict),
                        'paper_analysis': safe_get(result, 'paper_analysis', {}, dict),
                        'overall_assessment': safe_get(result, 'overall_assessment', 'No assessment available', str),
                        'processed_at': safe_get(result, 'processed_at', datetime.now().isoformat(), str),
                        'max_possible_score': safe_get(result, 'max_possible_score', 34, (int, float))
                    }
                    
                    # Convert numeric values to float
                    cleaned_result['total_score'] = float(cleaned_result['total_score'])
                    cleaned_result['percentage_score'] = float(cleaned_result['percentage_score'])
                    cleaned_result['max_possible_score'] = float(cleaned_result['max_possible_score'])
                
                cleaned_results.append(cleaned_result)
                
            except Exception as e:
                logger.error(f"Error cleaning result {i}: {str(e)}")
                # Add error result
                cleaned_results.append({
                    'filename': f'Error_Paper_{i+1}',
                    'total_score': 0.0,
                    'percentage_score': 0.0,
                    'quality_rating': 'Very Poor',
                    'appraise_ai_scores': {},
                    'detailed_feedback': {},
                    'paper_analysis': {},
                    'overall_assessment': f'Processing error: {str(e)}',
                    'processed_at': datetime.now().isoformat(),
                    'max_possible_score': 34.0
                })
        
        return cleaned_results
    
    def _create_summary_sheet(self, wb: Workbook, results: List[Dict[str, Any]]):
        """Create summary sheet with all papers overview"""
        ws = wb.create_sheet("APPRAISE-AI Summary")
        
        # Headers
        headers = [
            'Paper Title', 'Total Score', 'Total Score', 'Percentage', 'Quality Rating',
            'Title ID', 'Background', 'Objectives', 'Data Source', 'Eligibility', 
            'Ground Truth', 'Data Prep', 'Data Split', 'Processing Date'
        ]
        
        # Add headers
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # Add data
        for row, result in enumerate(results, 2):
            scores = result.get('appraise_ai_scores', {})
            
            data = [
                result.get('filename', 'Unknown'),
                result.get('total_score', 0),
                result.get('max_possible_score', 34),
                f"{result.get('percentage_score', 0):.1f}%",
                result.get('quality_rating', 'Unknown'),
                scores.get('title_identification', 0),
                scores.get('background', 0),
                scores.get('objectives', 0),
                scores.get('data_source', 0),
                scores.get('eligibility_criteria', 0),
                scores.get('ground_truth', 0),
                scores.get('data_preparation', 0),
                scores.get('data_splitting', 0),
                result.get('processed_at', '')[:10]  # Date only
            ]
            
            for col, value in enumerate(data, 1):
                cell = ws.cell(row=row, column=col, value=value)
                if col == 5:  # Quality rating column
                    cell.fill = self._get_quality_color(result.get('quality_rating', 'Unknown'))
        
        # Auto-adjust column widths
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
    
    def _create_individual_paper_sheet(self, wb: Workbook, result: Dict[str, Any], sheet_name: str):
        """Create individual paper detailed assessment sheet"""
        ws = wb.create_sheet(sheet_name)
        
        current_row = 1
        
        # Paper Information Section
        current_row = self._add_section_header(ws, current_row, "PAPER INFORMATION")
        
        paper_info = [
            ['Paper Title', result.get('filename', 'Unknown')],
            ['Processing Date', result.get('processed_at', '')[:19]],
            ['Total APPRAISE-AI Score', f"{result.get('total_score', 0)}/{result.get('max_possible_score', 34)}"],
            ['Percentage Score', f"{result.get('percentage_score', 0):.1f}%"],
            ['Quality Rating', result.get('quality_rating', 'Unknown')],
            ['', '']
        ]
        
        current_row = self._add_data_rows(ws, current_row, paper_info)
        
        # APPRAISE-AI Scores Section
        current_row = self._add_section_header(ws, current_row, "APPRAISE-AI CRITERION SCORES")
        
        scores = result.get('appraise_ai_scores', {})
        max_points = {'title_identification': 1, 'background': 1, 'objectives': 1, 'data_source': 8,
                      'eligibility_criteria': 3, 'ground_truth': 6, 'data_preparation': 7, 'data_splitting': 7}
        
        score_data = []
        for criterion, display_name in self.appraise_ai_criteria.items():
            score = scores.get(criterion, 0)
            max_score = max_points.get(criterion, 1)
            percentage = (score / max_score * 100) if max_score > 0 else 0
            score_data.append([display_name, f"{score:.1f}/{max_score}", f"{percentage:.1f}%"])
        
        score_data.append(['', '', ''])
        current_row = self._add_data_rows(ws, current_row, score_data)
        
        # Detailed Feedback for Each Criterion
        feedback = result.get('detailed_feedback', {})
        
        for criterion, display_name in self.appraise_ai_criteria.items():
            current_row = self._add_section_header(ws, current_row, f"{display_name.upper()} ASSESSMENT")
            
            criterion_feedback = feedback.get(criterion, {})
            
            feedback_data = [
                ['Score', f"{scores.get(criterion, 0):.1f}/{max_points.get(criterion, 1)}"],
                ['Feedback', criterion_feedback.get('feedback', 'No feedback available')],
                ['Strengths', '; '.join(criterion_feedback.get('strengths', []))],
                ['Weaknesses', '; '.join(criterion_feedback.get('weaknesses', []))],
                ['Suggestions', '; '.join(criterion_feedback.get('suggestions', []))],
                ['', '']
            ]
            
            # Add component scores if available
            component_scores = criterion_feedback.get('component_scores', {})
            if component_scores:
                feedback_data.insert(-1, ['Component Scores', ''])
                for component, score in component_scores.items():
                    feedback_data.insert(-1, [f"  {component.replace('_', ' ').title()}", f"{score:.2f}"])
            
            current_row = self._add_data_rows(ws, current_row, feedback_data)
        
        # Paper Analysis Section
        current_row = self._add_section_header(ws, current_row, "PAPER ANALYSIS")
        
        analysis = result.get('paper_analysis', {})
        analysis_data = [
            ['Paper Type', analysis.get('paper_type', 'Unknown')],
            ['Research Domain', analysis.get('research_domain', 'Unknown')],
            ['Main Contribution', analysis.get('main_contribution', 'Not analyzed')],
            ['Methodology Type', analysis.get('methodology_type', 'Unknown')],
            ['Technical Approach', analysis.get('technical_approach', 'Not specified')],
            ['Dataset Information', analysis.get('dataset_info', 'Not available')],
            ['Performance Metrics', analysis.get('performance_metrics', 'Not specified')],
            ['Algorithms Used', ', '.join(analysis.get('algorithms_used', []))],
            ['Has Clinical Application', analysis.get('has_clinical_application', 'Unknown')],
            ['Target Population', analysis.get('target_population', 'Not specified')],
            ['AI Terminology Used', ', '.join(analysis.get('ai_terminology_used', []))],
            ['', '']
        ]
        
        current_row = self._add_data_rows(ws, current_row, analysis_data)
        
        # Overall Assessment Section
        current_row = self._add_section_header(ws, current_row, "OVERALL APPRAISE-AI ASSESSMENT")
        
        assessment_data = [
            ['Assessment', result.get('overall_assessment', 'No assessment available')]
        ]
        
        current_row = self._add_data_rows(ws, current_row, assessment_data)
        
        # Format columns
        ws.column_dimensions['A'].width = 25
        ws.column_dimensions['B'].width = 80
    
    def _create_appraise_ai_criteria_sheet(self, wb: Workbook):
        """Create sheet explaining APPRAISE-AI criteria"""
        ws = wb.create_sheet("APPRAISE-AI Criteria")
        
        criteria_data = [
            ['APPRAISE-AI SCORING CRITERIA', '', ''],
            ['', '', ''],
            ['Criterion', 'Max Points', 'Description'],
            ['Title Identification', '1', 'AI terminology, outcome, and target population in title'],
            ['Background', '1', 'Clinical problem description and existing AI literature review'],
            ['Objectives', '1', 'Clear objectives and target population statement'],
            ['Data Source', '8', 'Dataset source, diversity, study period, and institutional settings'],
            ['Eligibility Criteria', '3', 'Inclusion/exclusion criteria with details and rationale'],
            ['Ground Truth', '6', 'Ground truth definition and collection methodology'],
            ['Data Preparation', '7', 'Feature engineering, missing data handling, transformations'],
            ['Data Splitting', '7', 'Train/validation/test splits and generalizability evaluation'],
            ['', '', ''],
            ['TOTAL POSSIBLE POINTS', '34', 'Sum of all APPRAISE-AI criteria'],
            ['', '', ''],
            ['QUALITY CLASSIFICATION', '', ''],
            ['Excellent (≥85%)', '≥29 points', 'High-quality AI study meeting most criteria excellently'],
            ['Good (70-84%)', '24-28 points', 'Well-designed study with minor methodological concerns'],
            ['Moderate (55-69%)', '19-23 points', 'Adequate study with some significant limitations'],
            ['Poor (40-54%)', '14-18 points', 'Study with major methodological flaws'],
            ['Very Poor (<40%)', '<14 points', 'Poor study design with critical methodological deficiencies'],
            ['', '', ''],
            ['DETAILED COMPONENTS', '', ''],
            ['Title Identification Components:', '', ''],
            ['• AI terminology (0.33 pts)', '', 'Use of "AI", "machine learning", "deep learning" etc.'],
            ['• Outcome stated (0.33 pts)', '', 'Target outcome clearly mentioned in title'],
            ['• Target population (0.34 pts)', '', 'Study population clearly identified'],
            ['', '', ''],
            ['Data Source Components:', '', ''],
            ['• Institution count (2 pts)', '', 'Single vs. multiple institutions'],
            ['• Study period (2 pts)', '', 'Start and end dates reported'],
            ['• Follow-up time (2 pts)', '', 'Length of follow-up if applicable'],
            ['• Setting diversity (2 pts)', '', 'Academic, community, international diversity'],
            ['', '', ''],
            ['Data Preparation Components:', '', ''],
            ['• Feature rationale (1.5 pts)', '', 'Justification for feature selection'],
            ['• Time windows (1.5 pts)', '', 'Temporal specifications for features'],
            ['• Missing data (1.5 pts)', '', 'Handling of incomplete data'],
            ['• Transformations (1.5 pts)', '', 'Data preprocessing and augmentation'],
            ['• Feature selection (1 pt)', '', 'Feature selection methodology'],
            ['', '', ''],
            ['Data Splitting Components:', '', ''],
            ['• Splitting method (3 pts)', '', 'How data divided into train/validation/test'],
            ['• Generalizability (2 pts)', '', 'Method to evaluate model generalizability'],
            ['• Data leakage prevention (2 pts)', '', 'Data leakage concerns addressed']
        ]
        
        # Add data to sheet
        for row_idx, row_data in enumerate(criteria_data, 1):
            for col_idx, value in enumerate(row_data, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                
                # Format headers
                if row_idx == 1:
                    cell.font = Font(bold=True, size=14)
                elif row_idx == 3 or 'CLASSIFICATION' in str(value) or 'COMPONENTS' in str(value):
                    cell.font = Font(bold=True)
        
        # Format columns
        ws.column_dimensions['A'].width = 30
        ws.column_dimensions['B'].width = 15
        ws.column_dimensions['C'].width = 60
    
    def _create_comparison_sheet(self, wb: Workbook, results: List[Dict[str, Any]]):
        """Create comparison sheet for multiple papers"""
        ws = wb.create_sheet("Papers Comparison")
        
        # Headers
        headers = ['Paper Title', 'Total Score', 'Percentage', 'Quality Rating'] + \
                 list(self.appraise_ai_criteria.values())
        
        # Add headers
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.font = Font(bold=True)
        
        # Add data
        for row, result in enumerate(results, 2):
            scores = result.get('appraise_ai_scores', {})
            
            data = [
                result.get('filename', 'Unknown'),
                result.get('total_score', 0),
                f"{result.get('percentage_score', 0):.1f}%",
                result.get('quality_rating', 'Unknown')
            ]
            
            # Add individual criterion scores
            for criterion in self.appraise_ai_criteria.keys():
                data.append(scores.get(criterion, 0))
            
            for col, value in enumerate(data, 1):
                ws.cell(row=row, column=col, value=value)
        
        # Add statistics
        if len(results) > 1:
            stats_start_row = len(results) + 4
            
            ws.cell(row=stats_start_row, column=1, value="STATISTICS").font = Font(bold=True)
            
            total_scores = [r.get('total_score', 0) for r in results]
            percentages = [r.get('percentage_score', 0) for r in results]
            
            stats = [
                ['Average Total Score', f"{sum(total_scores)/len(total_scores):.1f}"],
                ['Average Percentage', f"{sum(percentages)/len(percentages):.1f}%"],
                ['Highest Score', f"{max(total_scores):.1f}"],
                ['Lowest Score', f"{min(total_scores):.1f}"],
                ['Range', f"{max(total_scores) - min(total_scores):.1f}"]
            ]
            
            for i, (label, value) in enumerate(stats):
                ws.cell(row=stats_start_row + i + 1, column=1, value=label)
                ws.cell(row=stats_start_row + i + 1, column=2, value=value)
    
    def _add_section_header(self, ws, row: int, title: str) -> int:
        """Add section header and return next row"""
        cell = ws.cell(row=row, column=1, value=title)
        cell.font = Font(bold=True, size=12, color="FFFFFF")
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.alignment = Alignment(horizontal="left")
        return row + 1
    
    def _add_data_rows(self, ws, start_row: int, data: List[List]) -> int:
        """Add data rows and return next available row"""
        for i, row_data in enumerate(data):
            for j, value in enumerate(row_data):
                ws.cell(row=start_row + i, column=j + 1, value=value)
        return start_row + len(data)
    
    def _get_quality_color(self, quality_rating: str) -> PatternFill:
        """Get color fill based on quality rating"""
        colors = {
            'Excellent': PatternFill(start_color="00B050", end_color="00B050", fill_type="solid"),
            'Good': PatternFill(start_color="92D050", end_color="92D050", fill_type="solid"),
            'Moderate': PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid"),
            'Poor': PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid"),
            'Very Poor': PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
        }
        return colors.get(quality_rating, PatternFill())
    
    def _create_safe_sheet_name(self, filename: str) -> str:
        """Create safe sheet name from filename"""
        safe_name = Path(filename).stem
        # Remove invalid characters
        invalid_chars = ['[', ']', '*', '?', ':', '/', '\\', "'"]
        for char in invalid_chars:
            safe_name = safe_name.replace(char, '_')
        
        # Limit length (Excel sheet name limit is 31 characters)
        return safe_name[:31]
    
    # Legacy method for backward compatibility
    def create_scoring_excel(self, scoring_results: List[Dict[str, Any]], output_path: str):
        """Legacy method - redirects to APPRAISE-AI Excel creation"""
        self.create_appraise_ai_excel(scoring_results, output_path)
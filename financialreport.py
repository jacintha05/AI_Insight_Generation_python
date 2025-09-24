#!/usr/bin/env python3
"""
Enhanced Financial Report Generator – re-trained on Sandbox Company sample files
Professional report generation matching PDF format structure
Complete implementation with improved data extraction and formatting
"""

import pandas as pd
import json
import requests
import google.generativeai as genai
from concurrent.futures import ThreadPoolExecutor
import time
from typing import Dict, List, Tuple, Optional, Union
import logging
import numpy as np
from datetime import datetime
import re
from dataclasses import dataclass
from pathlib import Path
import openpyxl
from openpyxl import load_workbook
import warnings
import os
warnings.filterwarnings('ignore')

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)


# ------------------------------------------------------------------
# 1. FinancialMetrics dataclass (unchanged)
# ------------------------------------------------------------------
@dataclass
class FinancialMetrics:
    """Enhanced data class for financial metrics matching PDF structure"""
    # Core P&L metrics
    revenue: float = 0.0
    gross_profit: float = 0.0
    cogs: float = 0.0
    total_expenses: float = 0.0
    net_income: float = 0.0
    
    # Balance Sheet metrics
    cash_position: float = 0.0
    total_assets: float = 0.0
    total_liabilities: float = 0.0
    total_equity: float = 0.0
    
    # Detailed expense categories
    marketing_expenses: float = 0.0
    payroll_expenses: float = 0.0
    insurance: float = 0.0
    vehicle_expenses: float = 0.0
    rent_expenses: float = 0.0
    utilities: float = 0.0
    professional_fees: float = 0.0
    bank_charges: float = 0.0
    overhead_expenses: float = 0.0
    
    # Credit and debt metrics
    credit_card_debt: float = 0.0
    payroll_liabilities: float = 0.0
    accounts_payable: float = 0.0

    # -------------------- computed properties --------------------
    @property
    def profit_margin(self) -> float:
        return (self.net_income / max(self.revenue, 0.01)) * 100
    @property
    def gross_margin(self) -> float:
        return (self.gross_profit / max(self.revenue, 0.01)) * 100
    @property
    def operating_margin(self) -> float:
        op = self.gross_profit - self.total_expenses
        return (op / max(self.revenue, 0.01)) * 100
    @property
    def cogs_percentage(self) -> float:
        return (self.cogs / max(self.revenue, 0.01)) * 100
    @property
    def marketing_percentage(self) -> float:
        return (self.marketing_expenses / max(self.revenue, 0.01)) * 100
    @property
    def overhead_percentage(self) -> float:
        return (self.overhead_expenses / max(self.revenue, 0.01)) * 100
    @property
    def debt_to_assets_ratio(self) -> float:
        return (abs(self.total_liabilities) / max(abs(self.total_assets), 0.01)) * 100
    @property
    def current_ratio(self) -> float:
        return abs(self.cash_position) / max(abs(self.credit_card_debt), 0.01)


# ------------------------------------------------------------------
# 2. SANDBOX-TRAINED KEYWORD MAP
# ------------------------------------------------------------------
SANDBOX_KEYWORDS = {
    # ---------------  P&L  -----------------
    "revenue": {
        "primary": ["total for landscaping services", "total for income", "total income"],
        "secondary": ["landscaping services", "design income", "pest control services", "sales of product income", "services"]
    },
    "cogs": {
        "primary": ["total for cost of goods sold", "cost of goods sold"],
        "secondary": ["cost of goods sold"]
    },
    "gross_profit": {
        "primary": ["gross profit"],
        "secondary": ["gross margin"]
    },
    "total_expenses": {
        "primary": ["total for expenses", "total expenses"],
        "secondary": ["expenses", "total operating expenses"]
    },
    "net_income": {
        "primary": ["net income", "net operating income"],
        "secondary": ["net profit", "profit"],
        "exclude": ["gross", "before tax", "ebit", "ebitda"]
    },
    # ---------------  B/S  -----------------
   "cash_position": {
        "primary": [
            "cash and cash equivalents",
            "cash at bank",
            "cash on hand",
            "cash balance",
            "total cash",
            "cash position",
            "cash assets",
            "liquid assets"
        ],
        "secondary": [
            "checking account",
            "savings account",
            "bank balance",
            "current account",
            "cash",
            "petty cash",
            "cash in bank",
            "bank deposits"
        ],
        "patterns": [
            r".*cash.*end.*period",
            r".*cash.*balance.*",
            r".*bank.*total",
            r".*checking.*",
            r".*savings.*",
            r".*cash.*equivalent.*"
        ],
        "exclude": ["beginning", "opening", "flow", "payment", "receipt"]
    },
    "total_assets": {
        "primary": ["total for assets", "total assets"],
        "secondary": ["assets"]
    },
    "total_liabilities": {
        "primary": ["total for liabilities", "total liabilities"],
        "secondary": ["liabilities"]
    },
    "total_equity": {
        "primary": ["total for equity", "total equity", "shareholders equity"],
        "secondary": ["equity", "retained earnings"]
    },
    "accounts_payable": {
        "primary": ["accounts payable", "total for accounts payable"],
        "secondary": ["a/p"]
    },
    "credit_card_debt": {
        "primary": ["mastercard", "total for credit cards"],
        "secondary": ["credit card", "visa", "amex"],
        "aggregate": True
    },
    # ---------------  Expense buckets ------
    "marketing_expenses": {
        "primary": ["advertising"],
        "secondary": ["marketing", "promotion"]
    },
    "vehicle_expenses": {
        "primary": ["automobile", "fuel"],
        "secondary": ["vehicle", "auto"]
    },
    "rent_expenses": {
        "primary": ["rent or lease"],
        "secondary": ["rent"]
    },
    "utilities": {
        "primary": ["utilities", "total for utilities"],
        "secondary": ["gas and electric", "telephone", "electric", "water"]
    },
    "professional_fees": {
        "primary": ["legal & professional fees"],
        "secondary": ["accounting", "bookkeeper", "lawyer"]
    },
    "overhead_expenses": {
        "primary": ["office expenses", "maintenance and repair"],
        "secondary": ["meals and entertainment", "equipment rental"]
    }
}


# ------------------------------------------------------------------
# 3. FinancialReportGenerator class
# ------------------------------------------------------------------
class FinancialReportGenerator:
    """Enhanced Financial Report Generator matching PDF format structure"""

    def __init__(self, gemini_api_key: str = None, pdfco_api_key: str = None):
        self.GEMINI_API_KEY = gemini_api_key or os.getenv('GEMINI_API_KEY')
        self.PDFCO_API_KEY = pdfco_api_key or os.getenv('PDFCO_API_KEY')
        try:
            if self.GEMINI_API_KEY:
                genai.configure(api_key=self.GEMINI_API_KEY)
                self.model = genai.GenerativeModel('gemini-2.0-flash-exp')
                logger.info("Gemini AI configured successfully")
            else:
                logger.warning("No Gemini API key provided")
                self.model = None
        except Exception as e:
            logger.error(f"Error configuring Gemini AI: {e}")
            self.model = None

    # -------------------- helpers --------------------
    def clean_numeric_value(self, value):
        """Convert any Excel cell to float; return 0.0 on failure."""
        if pd.isna(value) or value is None or value == '':
            return 0.0
        if isinstance(value, (int, float)):
            return float(value) if not np.isnan(value) else 0.0
        str_val = str(value).strip().lower()
        if str_val in ['nan', 'none', '#n/a', 'n/a', '#null!', '#div/0!', '']:
            return 0.0
        is_negative = False
        if '(' in str(value) and ')' in str(value):
            is_negative = True
        cleaned = re.sub(r'[$,£€¥₹%\s\(\)]', '', str_val)
        if cleaned.startswith('-'):
            is_negative = True
            cleaned = cleaned[1:]
        try:
            return -float(cleaned) if is_negative else float(cleaned)
        except (ValueError, TypeError):
            numbers = re.findall(r'-?\d+\.?\d*', cleaned)
            return float(numbers[0]) if numbers else 0.0

    def extract_company_name(self, df: pd.DataFrame) -> str:
        """Grab company name from first few rows."""
        for i in range(min(10, len(df))):
            for j in range(min(5, len(df.columns))):
                cell = str(df.iloc[i, j]).strip()
                if len(cell) > 5 and any(k in cell.lower() for k in ['company', 'corp', 'inc', 'ltd', 'llc']):
                    return cell
        return "[Company Name Here]"

    # -------------------- excel analyser --------------------
    def analyze_excel_structure(self, file_path: str) -> dict:
        """Return dict keyed by sheet name with label/value pairs - Enhanced for better cash detection."""
        print(f"\n📊 ANALYSING: {file_path}")
        workbook = load_workbook(file_path, data_only=True)
        results = {}
        for sheet in workbook.sheetnames[:5]:
            try:
                df = pd.read_excel(file_path, sheet_name=sheet, header=None)
                data_rows = []
                
                # Enhanced row processing to catch more cash entries
                for row_idx, row in df.iterrows():
                    if row.isna().all():
                        continue
                    
                    # Get all non-empty values in the row
                    non_empty_cells = []
                    for col_idx, cell_value in enumerate(row):
                        if not pd.isna(cell_value) and str(cell_value).strip() != '':
                            non_empty_cells.append((col_idx, str(cell_value).strip()))
                    
                    if len(non_empty_cells) < 2:
                        continue
                    
                    # Strategy 1: Traditional first-last approach
                    first_cell = non_empty_cells[0][1]
                    last_cell = non_empty_cells[-1][1]
                    
                    # Strategy 2: Look for adjacent label-value pairs
                    for i in range(len(non_empty_cells) - 1):
                        current_label = non_empty_cells[i][1]
                        next_value = non_empty_cells[i + 1][1]
                        
                        # Check if current looks like a label
                        if (len(current_label) > 2 and 
                            not current_label.replace(' ', '').replace('.', '').replace(',', '').isdigit() and
                            not current_label.lower() in ['total', 'amount', 'balance']):
                            
                            numeric_val = self.clean_numeric_value(next_value)
                            if abs(numeric_val) > 0 or 'cash' in current_label.lower():
                                data_rows.append({
                                    'label': current_label,
                                    'numeric_value': numeric_val,
                                    'row_index': row_idx,
                                    'source': 'adjacent_pair'
                                })
                    
                    # Strategy 3: Traditional approach
                    if (len(first_cell) > 2 and 
                        not first_cell.replace(' ', '').replace('.', '').replace(',', '').isdigit()):
                        numeric = self.clean_numeric_value(last_cell)
                        if abs(numeric) > 0 or 'cash' in first_cell.lower():
                            data_rows.append({
                                'label': first_cell,
                                'numeric_value': numeric,
                                'row_index': row_idx,
                                'source': 'first_last'
                            })
                    
                    # Strategy 4: Special cash detection - look for any cash-related term in the row
                    for col_idx, cell_value in non_empty_cells:
                        if any(cash_term in cell_value.lower() for cash_term in 
                            ['cash', 'bank', 'checking', 'savings', 'chequing']):
                            # Look for numbers in the same row
                            for other_col_idx, other_value in non_empty_cells:
                                if col_idx != other_col_idx:
                                    numeric_val = self.clean_numeric_value(other_value)
                                    if abs(numeric_val) > 0:
                                        data_rows.append({
                                            'label': cell_value,
                                            'numeric_value': numeric_val,
                                            'row_index': row_idx,
                                            'source': 'cash_special'
                                        })
                                        break
                
                # Remove duplicates while preserving best matches
                unique_data_rows = []
                seen_labels = set()
                
                # Prioritize cash_special, then adjacent_pair, then first_last
                priority_order = ['cash_special', 'adjacent_pair', 'first_last']
                
                for source_type in priority_order:
                    for row in data_rows:
                        if row['source'] == source_type and row['label'] not in seen_labels:
                            unique_data_rows.append(row)
                            seen_labels.add(row['label'])
                
                results[sheet] = {
                    'data_rows': unique_data_rows,
                    'company_name': self.extract_company_name(df),
                    'total_rows': len(df),
                    'cols': len(df.columns)
                }
                print(f"   Sheet '{sheet}' → {len(unique_data_rows)} data rows")
                
                # Debug: Show any cash-related entries found
                cash_entries = [row for row in unique_data_rows 
                            if any(term in row['label'].lower() for term in 
                                    ['cash', 'bank', 'checking', 'savings', 'chequing'])]
                if cash_entries:
                    print(f"   💰 Cash entries found in '{sheet}':")
                    for entry in cash_entries:
                        print(f"      - {entry['label']} = ${entry['numeric_value']:,.2f} (source: {entry['source']})")
                        
            except Exception as e:
                logger.warning(f"Sheet {sheet} skipped: {e}")
        return results

    

    def _enhanced_cash_detection_with_debug(self, all_data_rows: List[dict]) -> float:
        """Enhanced cash position detection with comprehensive debugging"""
        print(f"\n🔍 DEBUGGING CASH DETECTION")
        print(f"Total rows to analyze: {len(all_data_rows)}")
        print("=" * 60)
        
        # First, let's see ALL potential cash-related entries
        print("\n📋 ALL ROWS CONTAINING CASH-RELATED TERMS:")
        cash_related_terms = ['CASH AT END OF PERIOD','cash', 'bank', 'checking', 'chequing', 'savings', 'deposit', 
                            'liquid', 'money', 'fund', 'balance', 'account', 'petty cash',
                            'cash equivalents', 'current account', 'cash on hand']
        
        potential_cash_entries = []
        
        for i, row in enumerate(all_data_rows):
            label = row['label'].lower()
            value = row['numeric_value']
            sheet_name = row.get('sheet_name', 'unknown')
            
            # Check if any cash term is in the label
            found_terms = [term for term in cash_related_terms if term in label]
            
            if found_terms:
                potential_cash_entries.append({
                    'index': i,
                    'label': row['label'],
                    'label_lower': label,
                    'value': value,
                    'sheet_name': sheet_name,
                    'found_terms': found_terms
                })
                print(f"  {i:3d}. [{sheet_name:15s}] '{row['label'][:50]:50s}' = ${value:>12,.2f} | Terms: {found_terms}")
        
        print(f"\nFound {len(potential_cash_entries)} potential cash entries")
        
        # Strategy 1: Look for exact "Total for Cash and Cash Equivalents" (highest priority)
        print("\n🎯 STRATEGY 1: Looking for exact cash equivalents totals...")
        exact_total_patterns = [
            'total for cash and cash equivalents',
            'cash and cash equivalents total',
            'total cash and cash equivalents',
            'cash & cash equivalents total',
            'total for cash & cash equivalents'
        ]
        
        exact_matches = []
        for entry in potential_cash_entries:
            label = entry['label_lower']
            for pattern in exact_total_patterns:
                if pattern in label:
                    exact_matches.append({
                        'entry': entry,
                        'pattern': pattern,
                        'score': 100
                    })
                    print(f"  ✅ EXACT MATCH: '{entry['label']}' = ${entry['value']:,.2f}")
        
        if exact_matches:
            best_exact = max(exact_matches, key=lambda x: abs(x['entry']['value']))
            print(f"  🏆 BEST EXACT MATCH: ${best_exact['entry']['value']:,.2f}")
            return best_exact['entry']['value']
        else:
            print("  ❌ No exact matches found")
        
        # Strategy 2: Look for "Cash and Cash Equivalents" (without "total")
        print("\n🎯 STRATEGY 2: Looking for cash and cash equivalents (without total)...")
        cash_equiv_patterns = [
            'cash and cash equivalents',
            'cash & cash equivalents',
            'cash and equivalents',
            'cash equivalents'
        ]
        
        cash_equiv_matches = []
        for entry in potential_cash_entries:
            label = entry['label_lower']
            for pattern in cash_equiv_patterns:
                if pattern in label and 'total' not in label:
                    # Skip if it has excluding terms
                    exclude_terms = ['beginning', 'opening', 'flow', 'payment', 'receipt', 'expense', 'outflow']
                    if not any(exclude in label for exclude in exclude_terms):
                        cash_equiv_matches.append({
                            'entry': entry,
                            'pattern': pattern,
                            'score': 90
                        })
                        print(f"  ✅ CASH EQUIV: '{entry['label']}' = ${entry['value']:,.2f}")
        
        if cash_equiv_matches:
            best_equiv = max(cash_equiv_matches, key=lambda x: abs(x['entry']['value']))
            print(f"  🏆 BEST CASH EQUIV: ${best_equiv['entry']['value']:,.2f}")
            return best_equiv['entry']['value']
        else:
            print("  ❌ No cash equivalents matches found")
        
        # Strategy 3: Calculate by summing individual components
        print("\n🎯 STRATEGY 3: Looking for individual cash components...")
        components = {
            'chequing': {'value': 0, 'label': '', 'terms': ['chequing', 'checking']},
            'savings': {'value': 0, 'label': '', 'terms': ['savings']},
            'petty_cash': {'value': 0, 'label': '', 'terms': ['petty cash', 'cash on hand']},
            'undeposited': {'value': 0, 'label': '', 'terms': ['undeposited funds', 'undeposited']},
            'other_cash': {'value': 0, 'label': '', 'terms': ['other cash', 'miscellaneous cash']}
        }
        
        for entry in potential_cash_entries:
            label = entry['label_lower']
            value = entry['value']
            
            # Skip excluded terms
            exclude_terms = ['beginning', 'opening', 'flow', 'payment', 'receipt', 'expense', 'outflow']
            if any(exclude in label for exclude in exclude_terms):
                continue
            
            # Match to components
            for comp_name, comp_data in components.items():
                for term in comp_data['terms']:
                    if term in label:
                        if abs(value) > abs(comp_data['value']):
                            comp_data['value'] = value
                            comp_data['label'] = entry['label']
                        break
        
        # Show component results
        total_components = 0
        found_components = []
        for comp_name, comp_data in components.items():
            if comp_data['value'] != 0:
                total_components += comp_data['value']
                found_components.append(f"{comp_name}: {comp_data['label']} = ${comp_data['value']:,.2f}")
                print(f"  ✅ {comp_name.upper()}: '{comp_data['label']}' = ${comp_data['value']:,.2f}")
        
        if found_components:
            print(f"  🧮 TOTAL COMPONENTS: ${total_components:,.2f}")
            return total_components
        else:
            print("  ❌ No individual components found")
        
        # Strategy 4: Look for any cash-related terms with reasonable values
        print("\n🎯 STRATEGY 4: Looking for any reasonable cash entries...")
        reasonable_cash_candidates = []
        
        for entry in potential_cash_entries:
            label = entry['label_lower']
            value = entry['value']
            
            # Skip excluded terms
            exclude_terms = ['beginning', 'opening', 'flow', 'payment', 'receipt', 'expense', 'outflow', 
                            'accounts payable', 'payable', 'liability', 'debt']
            if any(exclude in label for exclude in exclude_terms):
                continue
            
            # Look for reasonable cash amounts (not too small, not unreasonably large)
            if 0 <= abs(value) <= 10000000:  # Between 0 and 10M
                score = 0
                
                # Priority scoring
                if 'cash' in label:
                    score += 50
                if 'bank' in label:
                    score += 30
                if 'balance' in label:
                    score += 20
                if any(term in label for term in ['checking', 'chequing', 'savings']):
                    score += 40
                
                # Balance sheet context bonus
                sheet_name = entry.get('sheet_name', '').lower()
                if any(bs in sheet_name for bs in ['balance', 'position', 'statement']):
                    score += 20
                
                if score > 0:
                    reasonable_cash_candidates.append({
                        'entry': entry,
                        'score': score
                    })
                    print(f"  ✅ CANDIDATE: '{entry['label']}' = ${value:,.2f} (score: {score})")
        
        if reasonable_cash_candidates:
            best_candidate = max(reasonable_cash_candidates, key=lambda x: x['score'])
            print(f"  🏆 BEST CANDIDATE: ${best_candidate['entry']['value']:,.2f}")
            return best_candidate['entry']['value']
        else:
            print("  ❌ No reasonable candidates found")
        
        print("\n❌ CASH POSITION DETECTION FAILED - No suitable entries found")
        return 0.0


    def debug_cash_extraction(self, file_paths: Dict[str, str]):
        """Debug method to specifically test cash extraction"""
        print("\n🚀 DEBUGGING CASH EXTRACTION PROCESS")
        print("=" * 70)
        
        # Analyze Excel structure
        all_analysis = {}
        for f_type, f_path in file_paths.items():
            if Path(f_path).exists():
                print(f"\n📊 Analyzing file: {f_path}")
                file_analysis = self.analyze_excel_structure(f_path)
                all_analysis.update(file_analysis)
        
        if not all_analysis:
            print("❌ No data found in files")
            return 0.0
        
        # Collect all data rows
        all_data_rows = []
        for sheet_name, sheet_data in all_analysis.items():
            rows = sheet_data['data_rows']
            for row in rows:
                row['sheet_name'] = sheet_name
                all_data_rows.append(row)
        
        print(f"\n📋 Total data rows collected: {len(all_data_rows)}")
        
        # Run enhanced cash detection with debugging
        cash_position = self._enhanced_cash_detection_with_debug(all_data_rows)
        
        print(f"\n🏆 FINAL CASH POSITION: ${cash_position:,.2f}")
        return cash_position


# Add this method to your FinancialReportGenerator class
# Then call it like this in your main function:

# Usage example:
# generator = FinancialReportGenerator()
# files = {"file1": "path/to/your/file.xlsx"}
# cash_amount = generator.debug_cash_extraction(files)


    def _extract_label_value_pairs(self, row) -> List[Tuple[str, any]]:
        """Extract possible label-value pairs from a row"""
        pairs = []
        non_empty = row.dropna()
        
        if len(non_empty) < 2:
            return pairs
        
        # Convert to list for easier indexing
        values = non_empty.tolist()
        
        # Strategy 1: First column as label, last column as value
        if len(values) >= 2:
            pairs.append((values[0], values[-1]))
        
        # Strategy 2: Look for text-number combinations
        for i in range(len(values) - 1):
            current = values[i]
            next_val = values[i + 1]
            
            # Check if current looks like a label and next like a number
            if (isinstance(current, str) and 
                len(str(current).strip()) > 2 and 
                not str(current).replace(' ', '').isdigit()):
                
                numeric_next = self.clean_numeric_value(next_val)
                if abs(numeric_next) > 0 or 'cash' in str(current).lower():
                    pairs.append((current, next_val))
        
        # Strategy 3: For cash specifically, look for any cash-related label
        for i, value in enumerate(values):
            if isinstance(value, str) and any(cash_term in value.lower() 
                                        for cash_term in ['cash', 'bank', 'checking', 'savings']):
                # Look for a number in the same row
                for j in range(len(values)):
                    if j != i:
                        numeric_val = self.clean_numeric_value(values[j])
                        if abs(numeric_val) > 0:
                            pairs.append((value, values[j]))
                            break
        
        return pairs
    
    def _find_best_matches(self, all_data_rows: List[dict], config: dict, metric: str) -> List[dict]:
        """Find best matches for a metric using enhanced scoring"""
        matches = []
        
        for row in all_data_rows:
            label = row['label'].lower()
            value = row['numeric_value']
            
            # Skip if excluded
            exclude_terms = config.get('exclude', [])
            if any(exclude_term in label for exclude_term in exclude_terms):
                continue
            
            score = 0
            match_type = None
            
            # Check primary keywords (highest score)
            primary_keywords = config.get('primary', [])
            for keyword in primary_keywords:
                if keyword in label:
                    score += 100
                    match_type = 'primary'
                    break
            
            # Check secondary keywords (medium score)
            if score == 0:
                secondary_keywords = config.get('secondary', [])
                for keyword in secondary_keywords:
                    if keyword in label:
                        score += 50
                        match_type = 'secondary'
                        break
            
            # Check regex patterns (high score)
            if score == 0 and 'patterns' in config:
                patterns = config.get('patterns', [])
                for pattern in patterns:
                    if re.search(pattern, label, re.IGNORECASE):
                        score += 80
                        match_type = 'pattern'
                        break
            
            # Add bonus for larger absolute values (indicates importance)
            if score > 0:
                if abs(value) > 100000:
                    score += 20
                elif abs(value) > 10000:
                    score += 10
                elif abs(value) > 1000:
                    score += 5
                
                matches.append({
                    'label': row['label'],
                    'numeric_value': value,
                    'sheet_name': row['sheet_name'],
                    'score': score,
                    'match_type': match_type,
                    'row_index': row.get('row_index', 0)
                })
        
        # Sort by score (descending) and return
        matches.sort(key=lambda x: x['score'], reverse=True)
        return matches
    
    def _enhanced_cash_detection(self, all_data_rows: List[dict]) -> float:
        """
        Enhanced cash detection that prioritizes Cash Flow statement
        Specifically looks for "CASH AT END OF PERIOD" first
        """
        print(f"\n💰 ENHANCED CASH DETECTION - CASH FLOW PRIORITY")
        print("=" * 60)
        
        # STRATEGY 1: Look for "CASH AT END OF PERIOD" from Cash Flow statement (highest priority)
        print("\n🎯 STRATEGY 1: Looking for 'CASH AT END OF PERIOD' from Cash Flow...")
        
        cash_flow_candidates = []
        for row in all_data_rows:
            sheet_name = row.get('sheet_name', '').lower()
            label = row.get('label', '').strip()
            label_lower = label.lower()
            value = row.get('numeric_value', 0)
            
            # Check if this is from a cash flow sheet
            is_cash_flow_sheet = any(cf_term in sheet_name for cf_term in [
                'cash flow', 'cashflow', 'cash_flow', 'statement of cash flows'
            ])
            
            if is_cash_flow_sheet:
                # Look for exact "CASH AT END OF PERIOD" matches
                if any(pattern in label_lower for pattern in [
                    'cash at end of period',
                    'cash at end',
                    'ending cash',
                    'cash balance at end',
                    'end of period cash'
                ]):
                    cash_flow_candidates.append({
                        'label': label,
                        'value': value,
                        'sheet_name': row.get('sheet_name', ''),
                        'score': 1000,
                        'method': 'cash_flow_ending'
                    })
                    print(f"  ✅ FOUND: '{label}' = ${value:,.2f} (from {row.get('sheet_name', '')})")
        
        if cash_flow_candidates:
            best = max(cash_flow_candidates, key=lambda x: x['score'])
            print(f"\n🏆 STRATEGY 1 SUCCESS: ${best['value']:,.2f}")
            return best['value']
        else:
            print("  ❌ No 'Cash at End of Period' found in cash flow statements")
        
        # STRATEGY 2: Look for "Total for Cash and Cash Equivalent" from Balance Sheet
        print("\n🎯 STRATEGY 2: Looking for 'Total for Cash and Cash Equivalent' from Balance Sheet...")
        
        balance_sheet_candidates = []
        for row in all_data_rows:
            sheet_name = row.get('sheet_name', '').lower()
            label = row.get('label', '').strip()
            label_lower = label.lower()
            value = row.get('numeric_value', 0)
            
            # Check if this is from a balance sheet
            is_balance_sheet = any(bs_term in sheet_name for bs_term in [
                'balance sheet', 'balance_sheet', 'statement of financial position'
            ])
            
            if is_balance_sheet:
                # Look for total cash equivalents
                if any(pattern in label_lower for pattern in [
                    'total for cash and cash equivalent',
                    'total cash and cash equivalent', 
                    'cash and cash equivalent total',
                    'total for cash and cash equivalents',
                    'total cash and cash equivalents'
                ]):
                    balance_sheet_candidates.append({
                        'label': label,
                        'value': value,
                        'sheet_name': row.get('sheet_name', ''),
                        'score': 900,
                        'method': 'balance_sheet_total'
                    })
                    print(f"  ✅ FOUND: '{label}' = ${value:,.2f} (from {row.get('sheet_name', '')})")
        
        if balance_sheet_candidates:
            best = max(balance_sheet_candidates, key=lambda x: abs(x['value']))
            print(f"\n🏆 STRATEGY 2 SUCCESS: ${best['value']:,.2f}")
            return best['value']
        else:
            print("  ❌ No 'Total Cash and Cash Equivalent' found in balance sheet")
        
        # STRATEGY 3: Sum individual cash components from Balance Sheet
        print("\n🎯 STRATEGY 3: Summing individual cash components...")
        
        cash_components = {}
        component_keywords = {
            'chequing': ['chequing', 'checking', 'current account'],
            'savings': ['savings account', 'savings'],
            'undeposited': ['undeposited funds', 'undeposited'],
            'petty_cash': ['petty cash', 'cash on hand'],
            'cash_bank': ['cash at bank', 'bank cash']
        }
        
        for row in all_data_rows:
            label = row.get('label', '').strip()
            label_lower = label.lower()
            value = row.get('numeric_value', 0)
            
            # Skip if clearly excluded terms
            exclude_terms = ['beginning', 'opening', 'flow', 'payment', 'receipt', 'change']
            if any(exclude in label_lower for exclude in exclude_terms):
                continue
            
            # Match to component types
            for comp_type, keywords in component_keywords.items():
                for keyword in keywords:
                    if keyword in label_lower and abs(value) > 0:
                        # Take the largest absolute value for each component type
                        if comp_type not in cash_components or abs(value) > abs(cash_components[comp_type]['value']):
                            cash_components[comp_type] = {
                                'label': label,
                                'value': value,
                                'sheet_name': row.get('sheet_name', '')
                            }
                        break
        
        if len(cash_components) >= 1:  # At least one component found
            total_components = sum(comp['value'] for comp in cash_components.values())
            print(f"  ✅ COMPONENTS FOUND:")
            for comp_type, comp_data in cash_components.items():
                print(f"     - {comp_type}: '{comp_data['label']}' = ${comp_data['value']:,.2f}")
            print(f"\n🏆 STRATEGY 3 SUCCESS: ${total_components:,.2f}")
            return total_components
        else:
            print("  ❌ No individual cash components found")
        
        # STRATEGY 4: Generic cash search (fallback)
        print("\n🎯 STRATEGY 4: Generic cash search (fallback)...")
        
        generic_candidates = []
        for row in all_data_rows:
            label = row.get('label', '').strip()
            label_lower = label.lower()
            value = row.get('numeric_value', 0)
            
            # Skip excluded terms
            exclude_terms = ['beginning', 'opening', 'flow', 'payment', 'receipt', 'change', 'increase', 'decrease']
            if any(exclude in label_lower for exclude in exclude_terms):
                continue
            
            # Look for any cash-related terms
            cash_terms = ['cash', 'bank']
            if any(term in label_lower for term in cash_terms) and abs(value) > 0:
                score = 0
                if 'cash' in label_lower:
                    score += 100
                if 'balance' in label_lower:
                    score += 50
                if 'total' in label_lower:
                    score += 25
                
                generic_candidates.append({
                    'label': label,
                    'value': value,
                    'score': score,
                    'method': 'generic_fallback'
                })
        
        if generic_candidates:
            best = max(generic_candidates, key=lambda x: x['score'])
            if best['score'] >= 100:  # Minimum confidence threshold
                print(f"  ✅ FOUND: '{best['label']}' = ${best['value']:,.2f} (score: {best['score']})")
                print(f"\n🏆 STRATEGY 4 SUCCESS: ${best['value']:,.2f}")
                return best['value']
        
        print("\n❌ ALL CASH DETECTION STRATEGIES FAILED")
        return 0.0
    # -------------------- metric extractor --------------------
    def extract_financial_metrics(self, all_sheets: dict) -> Tuple[FinancialMetrics, str]:
        """
        Enhanced financial metrics extraction with improved cash position detection
        1. Standard keyword matching using SANDBOX_KEYWORDS
        2. Enhanced cash position detection with multiple strategies
        3. Force detection for overheads and other key metrics
        4. Derive missing calculated values
        """
        print("\n💰 EXTRACTING METRICS (Enhanced with better cash detection)")
        m = FinancialMetrics()
        company_names = []

        # Collect all data rows with sheet context for enhanced analysis
        all_data_rows = []
        for sheet_name, sheet_data in all_sheets.items():
            company_names.append(sheet_data.get('company_name', ''))
            rows = sheet_data['data_rows']
            
            # Add sheet context to each row for better analysis
            for row in rows:
                row['sheet_name'] = sheet_name
                all_data_rows.append(row)

        # 1. Standard keyword-based extraction using existing SANDBOX_KEYWORDS
        for sheet_name, sheet_data in all_sheets.items():
            rows = sheet_data['data_rows']
            for metric, cfg in SANDBOX_KEYWORDS.items():
                current = getattr(m, metric)
                if current != 0 and metric != 'cash_position':  # Always try to improve cash position
                    continue
                
                best_label, best_val = "", 0
                for rw in rows:
                    lbl = rw['label'].lower()
                    val = rw['numeric_value']
                    
                    # Check primary keywords first
                    for kw in cfg.get('primary', []):
                        if kw in lbl:
                            exclude = cfg.get('exclude', [])
                            if not any(ex in lbl for ex in exclude):
                                if abs(val) > abs(best_val):
                                    best_label, best_val = rw['label'], val
                    
                    # Check secondary keywords only if no primary match found
                    if best_label == "":
                        for kw in cfg.get('secondary', []):
                            if kw in lbl:
                                exclude = cfg.get('exclude', [])
                                if not any(ex in lbl for ex in exclude):
                                    if abs(val) > abs(best_val):
                                        best_label, best_val = rw['label'], val
                
                if best_label:
                    setattr(m, metric, best_val)
                    print(f"   ✅ {metric:20} = ${best_val:>12,.2f}  ← {best_label}")

        # 2. Enhanced cash position detection with multiple strategies
        if m.cash_position == 0:
            cash_value = self._enhanced_cash_detection(all_data_rows)
            if cash_value != 0:
                m.cash_position = cash_value
                print(f"   🧲 Enhanced cash detection = ${cash_value:>12,.2f}")
            else:
                # Fallback to original FORCE method
                cash_candidates = []
                for sheet_data in all_sheets.values():
                    for rw in sheet_data['data_rows']:
                        lbl = rw['label'].lower()
                        val = rw['numeric_value']
                        if any(k in lbl for k in ('cash at end', 'ending cash', 'cash position',
                                                'total for bank accounts', 'checking', 'savings',
                                                'cash and cash equivalents', 'cash balance',
                                                'bank balance', 'current account', 'cash on hand')):
                            cash_candidates.append((rw['label'], val))
                if cash_candidates:
                    best_label, best_val = max(cash_candidates, key=lambda x: abs(x[1]))
                    m.cash_position = best_val
                    print(f"   🧲 FORCE cash_position  = ${best_val:>12,.2f}  ← {best_label}")

        # 3. FORCE overheads / operating expenses with expanded search terms
        if m.overhead_expenses == 0:
            oh_candidates = []
            for sheet_data in all_sheets.values():
                for rw in sheet_data['data_rows']:
                    lbl = rw['label'].lower()
                    val = rw['numeric_value']
                    if any(k in lbl for k in ('overheads', 'operating expenses', 'total expenses',
                                            'total for expenses', 'overhead costs', 'admin expenses',
                                            'administrative expenses', 'general expenses')):
                        oh_candidates.append((rw['label'], val))
            if oh_candidates:
                best_label, best_val = max(oh_candidates, key=lambda x: abs(x[1]))
                m.overhead_expenses = best_val
                print(f"   🧲 FORCE overhead_expenses = ${best_val:>12,.2f}  ← {best_label}")

        # 4. Enhanced revenue detection if still zero
        if m.revenue == 0:
            revenue_candidates = []
            for sheet_data in all_sheets.values():
                for rw in sheet_data['data_rows']:
                    lbl = rw['label'].lower()
                    val = rw['numeric_value']
                    if any(k in lbl for k in ('total revenue', 'gross revenue', 'sales revenue',
                                            'total sales', 'income', 'turnover', 'receipts')) and val > 0:
                        # Exclude expense-related items
                        if not any(ex in lbl for ex in ('expense', 'cost', 'deduction', 'discount')):
                            revenue_candidates.append((rw['label'], val))
            if revenue_candidates:
                best_label, best_val = max(revenue_candidates, key=lambda x: x[1])  # Take largest positive value
                m.revenue = best_val
                print(f"   🧲 FORCE revenue = ${best_val:>12,.2f}  ← {best_label}")

        # 5. Enhanced total expenses detection
        if m.total_expenses == 0:
            expense_candidates = []
            for sheet_data in all_sheets.values():
                for rw in sheet_data['data_rows']:
                    lbl = rw['label'].lower()
                    val = rw['numeric_value']
                    if any(k in lbl for k in ('total expenses', 'total costs', 'operating expenses',
                                            'total operating expenses', 'expense total')) and abs(val) > 0:
                        expense_candidates.append((rw['label'], abs(val)))  # Use absolute value for expenses
            if expense_candidates:
                best_label, best_val = max(expense_candidates, key=lambda x: x[1])
                m.total_expenses = best_val
                print(f"   🧲 FORCE total_expenses = ${best_val:>12,.2f}  ← {best_label}")

        # 6. Derive missing calculated values with improved logic
        if m.gross_profit == 0 and m.revenue > 0 and m.cogs > 0:
            m.gross_profit = m.revenue - m.cogs
            print(f"   🧮 Derived gross_profit = ${m.gross_profit:,.2f}")
        elif m.gross_profit == 0 and m.revenue > 0:
            # If no COGS, gross profit might equal revenue for service businesses
            for sheet_data in all_sheets.values():
                for rw in sheet_data['data_rows']:
                    if 'gross profit' in rw['label'].lower() and rw['numeric_value'] > 0:
                        m.gross_profit = rw['numeric_value']
                        print(f"   🧮 Found gross_profit = ${m.gross_profit:,.2f}")
                        break
        
        if m.net_income == 0:
            if m.gross_profit > 0 and m.total_expenses > 0:
                m.net_income = m.gross_profit - m.total_expenses
                print(f"   🧮 Derived net_income = ${m.net_income:,.2f}")
            elif m.revenue > 0 and m.total_expenses > 0:
                # Direct calculation if gross profit not available
                m.net_income = m.revenue - m.total_expenses - m.cogs
                print(f"   🧮 Calculated net_income = ${m.net_income:,.2f}")

        # 7. Validation and corrections
        # Ensure logical relationships between metrics
        if m.revenue > 0 and m.gross_profit > m.revenue:
            print(f"   ⚠️  Warning: Gross profit (${m.gross_profit:,.2f}) exceeds revenue (${m.revenue:,.2f})")
        
        if m.cash_position < 0:
            print(f"   ⚠️  Note: Negative cash position detected (${m.cash_position:,.2f})")

        # Determine company name
        company = max(set(company_names), key=company_names.count) if company_names else "[Company Name Here]"
        
        return m, company

    def _extract_cash_from_cashflow(self, all_data_rows: List[dict]) -> float:
        """Extract cash position specifically from Cash Flow statement"""
        print(f"\n💰 EXTRACTING CASH POSITION FROM CASH FLOW STATEMENT")
        print("=" * 60)
        
        # Filter to cash flow sheets only
        cashflow_rows = []
        for row in all_data_rows:
            sheet_name = row.get('sheet_name', '').lower()
            if any(cf_term in sheet_name for cf_term in ['cash flow', 'cashflow', 'cash_flow']):
                cashflow_rows.append(row)
        
        print(f"Found {len(cashflow_rows)} rows in cash flow sheets")
        
        if not cashflow_rows:
            print("❌ No cash flow sheets found!")
            return 0.0
        
        # Cash flow specific keywords (in order of priority)
        cashflow_keywords = [
            {
                'keywords': [
                    'cash at end of period',
                    'ending cash balance', 
                    'cash balance at end',
                    'cash at period end',
                    'cash and cash equivalents at end',
                    'ending cash and cash equivalents',
                    'cash at end',
                    'end of period cash'
                ],
                'score': 1000,
                'category': 'ending_balance'
            },
            {
                'keywords': [
                    'net cash and cash equivalents',
                    'net cash position',
                    'net cash balance', 
                    'total cash and cash equivalents',
                    'cash and cash equivalents total'
                ],
                'score': 900,
                'category': 'net_position'
            },
            {
                'keywords': [
                    'cash and cash equivalents',
                    'cash & cash equivalents',
                    'cash equivalents'
                ],
                'score': 800,
                'category': 'cash_equivalents'
            }
        ]
        
        # Terms to EXCLUDE in cash flow context
        exclude_terms = [
            'beginning', 'opening', 'start of period', 'from operating', 'from investing',
            'from financing', 'change in', 'increase in', 'decrease in', 'net change',
            'activities', 'flow from', 'used in', 'provided by', 'received', 'paid', 'payment'
        ]
        
        cash_candidates = []
        
        for i, row in enumerate(cashflow_rows):
            label = row.get('label', '').strip()
            label_lower = label.lower()
            value = row.get('numeric_value', 0)
            
            if not label or len(label) < 3:
                continue
            
            # Check for exclusion terms first
            excluded = False
            for exclude_term in exclude_terms:
                if exclude_term in label_lower:
                    excluded = True
                    break
            
            if excluded:
                continue
            
            # Check for cash keywords
            best_match = None
            best_score = 0
            
            for keyword_group in cashflow_keywords:
                for keyword in keyword_group['keywords']:
                    if keyword in label_lower:
                        if keyword_group['score'] > best_score:
                            best_score = keyword_group['score']
                            best_match = {
                                'category': keyword_group['category'],
                                'score': keyword_group['score'],
                                'label': label,
                                'value': value
                            }
            
            if best_match:
                cash_candidates.append(best_match)
                print(f"  Found: '{label[:50]:<50}' = ${value:>12,.2f} | Score: {best_score}")
        
        if not cash_candidates:
            return 0.0
        
        # Sort by score and select best
        cash_candidates.sort(key=lambda x: x['score'], reverse=True)
        best = cash_candidates[0]
        
        print(f"✅ Selected: '{best['label']}' = ${best['value']:,.2f}")
        return best['value']


    def _extract_cash_from_balance_sheet(self, all_data_rows: List[dict]) -> float:
        """Fallback method to extract cash from balance sheet"""
        balance_sheet_rows = []
        for row in all_data_rows:
            sheet_name = row.get('sheet_name', '').lower()
            if any(bs_term in sheet_name for bs_term in ['balance', 'position', 'statement of financial']):
                balance_sheet_rows.append(row)
        
        if not balance_sheet_rows:
            return 0.0
        
        bs_keywords = [
            'total cash and cash equivalents',
            'cash and cash equivalents', 
            'cash at bank',
            'cash position',
            'total cash'
        ]
        
        best_match = None
        best_score = 0
        
        for row in balance_sheet_rows:
            label = row.get('label', '').lower()
            value = row.get('numeric_value', 0)
            
            for keyword in bs_keywords:
                if keyword in label:
                    score = len(keyword) * 10
                    if 'total' in keyword:
                        score += 100
                    
                    if score > best_score and abs(value) > 0:
                        best_score = score
                        best_match = {'label': row.get('label', ''), 'value': value}
        
        if best_match:
            print(f"✅ Balance sheet cash: '{best_match['label']}' = ${best_match['value']:,.2f}")
            return best_match['value']
        
        return 0.0


    def _enhanced_cash_detection(self, all_data_rows: List[dict]) -> float:
        """Updated cash detection that prioritizes cash flow statements"""
        # First try cash flow
        cash_from_flow = self._extract_cash_from_cashflow(all_data_rows)
        
        if cash_from_flow != 0.0:
            return cash_from_flow
        
        # Fallback to balance sheet
        print("⚠️ No cash found in cash flow - checking balance sheet")
        return self._extract_cash_from_balance_sheet(all_data_rows)


        
            # -------------------- full pipeline --------------------
    def process_excel_data(self, file_paths: Dict[str, str]) -> dict:
            """Analyse every file→sheet→extract metrics."""
            print("\n🚀 PROCESSING UPLOADED EXCEL FILES")
            all_analysis = {}
            for f_type, f_path in file_paths.items():
                if Path(f_path).exists():
                    all_analysis.update(self.analyze_excel_structure(f_path))
                else:
                    logger.warning(f"File not found: {f_path}")

            extracted_data = {
                'company_name': '[Company Name Here]',
                'period': 'January-December 2024',
                'current_date': datetime.now().strftime('%B %d, %Y'),
                'current_time': datetime.now().strftime('%I:%M %p'),
                'report_date': f"As of {datetime.now().strftime('%B %d, %Y')}",
                'raw_data': {},
                'processed_data': {},
                'metrics': {},
                'analysis_summary': {}
            }

            if all_analysis:
                metrics, company = self.extract_financial_metrics(all_analysis)
                extracted_data.update({
                    'company_name': company,
                    'metrics': metrics.__dict__,
                    'analysis_summary': {
                        'total_files': len(file_paths),
                        'sheets_found': len(all_analysis),
                        'metrics_extracted': sum(1 for v in metrics.__dict__.values() if v != 0),
                        'company_identified': company != '[Company Name Here]',
                        'data_quality': 'Strong' if metrics.revenue else 'Limited'
                    }
                })
            else:
                extracted_data['analysis_summary'] = {'data_quality': 'Poor'}
            return extracted_data

    # ------------------------------------------------------------------
    # 4. PROFESSIONAL REPORT GENERATION (ORIGINAL LONG METHODS)
    # ------------------------------------------------------------------
    def generate_professional_analysis(self, financial_data: Dict) -> str:
        """Generate professional financial analysis matching PDF format"""
        try:
            company_name = financial_data.get('company_name', '[Company Name Here]')
            current_date = financial_data.get('current_date', datetime.now().strftime('%B %d, %Y'))
            current_time = financial_data.get('current_time', datetime.now().strftime('%I:%M %p'))
            report_date = financial_data.get('report_date', f"As of {datetime.now().strftime('%B %d, %Y')}")
            metrics = financial_data.get('metrics', {})
            revenue = max(metrics.get('revenue', 0), 0.01)
            gross_profit = metrics.get('gross_profit', 0)
            net_income = metrics.get('net_income', 0)
            cash_position = metrics.get('cash_position', 0)
            cogs = metrics.get('cogs', 0)
            total_expenses = metrics.get('total_expenses', 0)
            marketing_expenses = metrics.get('marketing_expenses', 0)
            overhead_expenses = metrics.get('overhead_expenses', 0)
            gross_margin = (gross_profit / revenue * 100) if revenue > 0.01 else 0
            operating_income = gross_profit - total_expenses if gross_profit > 0 and total_expenses > 0 else net_income
            operating_margin = (operating_income / revenue * 100) if revenue > 0.01 else 0
            profit_margin = (net_income / revenue * 100) if revenue > 0.01 else 0
            cogs_ratio = (cogs / revenue * 100) if revenue > 0.01 else 0
            marketing_ratio = (marketing_expenses / revenue * 100) if revenue > 0.01 else 0
            financial_health = "Strong"
            if profit_margin < 5:
                financial_health = "Concerning"
            elif profit_margin < 15:
                financial_health = "Average"
            elif profit_margin > 50:
                financial_health = "Excellent"
            report = f"""# Financial Insights and Advisory Report

{report_date}
Reporting Period: {financial_data.get('period', 'March 2024 - February 2025')} | **Generated on**: {current_date} ({current_time})

## {company_name}
[Company Address and other details]

---

## EXECUTIVE OVERVIEW

**Financial Health**: {financial_health}

| **Key Metrics** | **Value** |
|-----------------|-----------|
| Revenue | ${revenue:,.2f} |
| Gross Margin | {gross_margin:.2f}% (${gross_profit:,.2f}) |
| Operating Margin | {operating_margin:.2f}% (${operating_income:,.2f}) |
| Net Income | ${net_income:,.2f} |


**Primary Finding**: {self._generate_primary_finding(metrics, financial_health)}

---

## Insights

### 💡 Insight 1: {self._generate_insight_1_title(metrics)}

**Data Analysis**
• Metric: Profit Margin = (Profit / Revenue) * 100% = {profit_margin:.2f}%; 
• Performance: {self._analyze_profitability_performance(profit_margin, cash_position)}
• Impact: {self._analyze_profitability_impact(profit_margin, cash_position)}

**Root Cause**
• Driver: {self._identify_profitability_driver(metrics)}
• Factors: {self._identify_profitability_factors(metrics)}

**Recommendations**
- Immediate: {self._recommend_immediate_profitability_action(metrics)}
- Short-term: {self._recommend_shortterm_profitability_action(metrics)}
- Investment: ${self._calculate_profitability_investment(metrics):,.0f}
- Benefit: {self._calculate_profitability_benefit(metrics)}
- ROI: {self._calculate_profitability_roi(metrics)}

**Advisory Questions**
- {self._generate_profitability_question_1(metrics)}
- {self._generate_profitability_question_2(metrics)}

### 💡 Insight 2: {self._generate_insight_2_title(metrics)}

**Data Analysis**
• Metric: Marketing Expense = ${marketing_expenses:,.2f}; Revenue = ${revenue:,.2f}
• Performance: Marketing represents {marketing_ratio:.1f}% of revenue
• Impact: {self._analyze_marketing_impact(marketing_expenses, revenue)}

**Root Cause**
• Driver: {self._identify_marketing_driver(marketing_expenses, revenue)}
• Factors: {self._identify_marketing_factors(marketing_expenses)}

**Recommendations**
- Immediate: {self._recommend_immediate_marketing_action(marketing_expenses)}
- Short-term: {self._recommend_shortterm_marketing_action(marketing_expenses)}
- Investment: ${self._calculate_marketing_investment():,.0f}
- Benefit: {self._calculate_marketing_benefit(marketing_expenses)}
- ROI: {self._calculate_marketing_roi()}

**Advisory Questions**
- {self._generate_marketing_question_1()}
- {self._generate_marketing_question_2()}

### 💡 Insight 3: {self._generate_insight_3_title(metrics)}

**Data Analysis**
• Metric: COGS Ratio = (COGS / Revenue) * 100% = {cogs_ratio:.2f}%
• Performance: {self._analyze_cogs_performance(cogs_ratio)}
• Impact: {self._analyze_cogs_impact(cogs_ratio)}

**Root Cause**
• Driver: {self._identify_cogs_driver(cogs_ratio)}
• Factors: {self._identify_cogs_factors(metrics)}

**Recommendations**
- Immediate: {self._recommend_immediate_cogs_action(cogs_ratio)}
- Short-term: {self._recommend_shortterm_cogs_action(cogs_ratio)}
- Investment: ${self._calculate_cogs_investment():,.0f}
- Benefit: {self._calculate_cogs_benefit(cogs_ratio)}
- ROI: {self._calculate_cogs_roi()}

**Advisory Questions**
- {self._generate_cogs_question_1()}
- {self._generate_cogs_question_2()}

### 💡 Insight 4: {self._generate_insight_4_title(metrics)}

**Data Analysis**
• Metric: Overheads = ${overhead_expenses:,.2f}; Revenue = ${revenue:,.2f}
• Performance: {self._analyze_overhead_performance(overhead_expenses, revenue)}
• Impact: {self._analyze_overhead_impact(overhead_expenses, revenue)}

**Root Cause**
• Driver: {self._identify_overhead_driver(overhead_expenses)}
• Factors: {self._identify_overhead_factors(overhead_expenses)}

**Recommendations**
- Immediate: {self._recommend_immediate_overhead_action(overhead_expenses)}
- Short-term: {self._recommend_shortterm_overhead_action(overhead_expenses)}
- Investment: ${self._calculate_overhead_investment():,.0f}
- Benefit: {self._calculate_overhead_benefit(overhead_expenses)}
- ROI: {self._calculate_overhead_roi()}

**Advisory Questions**
- {self._generate_overhead_question_1()}
- {self._generate_overhead_question_2()}

### 💡 Insight 5: Data Quality and Strategic Recommendations

**Data Analysis**
• Metric: Missing data on key balance sheet and cash flow items
• Performance: {financial_data['analysis_summary'].get('data_quality', 'Limited')} data quality
• Impact: {self._analyze_data_quality_impact(financial_data)}

**Root Cause**
• Driver: Insufficient data capture and reporting processes
• Factors: Need for comprehensive financial management system

**Recommendations**
- Immediate: Improve data collection and reporting processes
- Short-term: Implement comprehensive financial management system
- Investment: $10,000 (for new accounting software and training)
- Benefit: Enhanced financial insights and decision-making capability
- ROI: Improved strategic planning and financial control

**Advisory Questions**
- What steps can be taken to improve data quality and completeness?
- What financial reporting systems are being used and how can they be optimized?

---

## FORECASTING

**12-Month Projections**: (based on current data trends and assuming consistent performance)

| **Metric** | **Current** | **Projected** |
|------------|-------------|---------------|
| Revenue | ${revenue:,.2f} | ${revenue * 1.2:,.2f} (20% growth) |
| Net Margin | {profit_margin:.2f}% | {min(profit_margin + 1, 85):.1f}% (maintaining/improving margins) |
| Cash Flow | ${cash_position:,.2f} | ${cash_position + (revenue * 0.15):,.2f} |
| Investment Needed | - | $15,000 (for system improvements) |

**Scenarios**:

| **Scenario** | **Revenue** | **Income** |
|--------------|-------------|------------|
| Conservative | ${revenue * 1.05:,.0f} | ${net_income * 1.05:,.0f} |
| Base Case | ${revenue * 1.2:,.0f} | ${net_income * 1.25:,.0f} |
| Optimistic | ${revenue * 1.4:,.0f} | ${net_income * 1.5:,.0f} |

---

## ACTION ROADMAP

**Immediate (0-90 days)**

1. {self._generate_immediate_action_1(metrics)} - Cost: ${self._calculate_action_1_cost():,.0f}, Benefit: {self._calculate_action_1_benefit()}
2. {self._generate_immediate_action_2(metrics)} - Cost: ${self._calculate_action_2_cost():,.0f}, Benefit: {self._calculate_action_2_benefit()}  
3. {self._generate_immediate_action_3(metrics)} - Cost: ${self._calculate_action_3_cost():,.0f}, Benefit: {self._calculate_action_3_benefit()}

**Strategic (3-12 months)**

1. {self._generate_strategic_action_1(metrics)} - Investment: ${self._calculate_strategic_1_investment():,.0f}, ROI: {self._calculate_strategic_1_roi()}
2. {self._generate_strategic_action_2(metrics)} - Investment: ${self._calculate_strategic_2_investment():,.0f}, ROI: {self._calculate_strategic_2_roi()}

---

## RISK ASSESSMENT

**Top 3 Risks** (based on data analysis):

1. {self._identify_risk_1(metrics)} - Impact: ${self._calculate_risk_1_impact(metrics):,.0f} - Mitigation: {self._recommend_risk_1_mitigation()}
2. {self._identify_risk_2(metrics)} - Impact: ${self._calculate_risk_2_impact(metrics):,.0f} - Mitigation: {self._recommend_risk_2_mitigation()}
3. {self._identify_risk_3(metrics)} - Impact: ${self._calculate_risk_3_impact():,.0f} - Mitigation: {self._recommend_risk_3_mitigation()}

---

## EXECUTIVE SUMMARY

**Bottom Line**: {self._generate_bottom_line(metrics, financial_health)}

**Priority**: {self._identify_top_priority(metrics)}

**Investment**: ${self._calculate_total_investment():,.0f} (total recommended investment)

**Expected Benefit**: ${self._calculate_total_expected_benefit(metrics):,.0f} annual improvement

**Timeline**: {self._estimate_timeline(metrics)}
"""
            return report
        except Exception as e:
            logger.error(f"Error generating professional analysis: {e}")
            return self._generate_fallback_report(financial_data)

    # ------------------------------------------------------------------
    # 5. HELPER METHODS FOR DYNAMIC CONTENT (ALL ORIGINAL)
    # ------------------------------------------------------------------
    def _generate_primary_finding(self, metrics, financial_health):
        revenue = metrics.get('revenue', 0)
        profit_margin = (metrics.get('net_income', 0) / revenue * 100) if revenue > 0 else 0
        cash_position = metrics.get('cash_position', 0)
        if profit_margin > 70:
            return f"The company demonstrates exceptionally strong profitability with a {profit_margin:.1f}% profit margin, indicating highly efficient operations and strong market position."
        elif profit_margin > 30:
            return f"Strong profitability with {profit_margin:.1f}% profit margin, though cash management optimization could enhance financial flexibility."
        elif profit_margin > 10:
            return f"Moderate profitability at {profit_margin:.1f}% margin with opportunities for operational efficiency improvements."
        else:
            return f"Profitability challenges identified with {profit_margin:.1f}% margin requiring immediate attention to cost structure and revenue optimization."

    def _generate_insight_1_title(self, metrics):
        profit_margin = (metrics.get('net_income', 0) / metrics.get('revenue', 1) * 100)
        cash_position = metrics.get('cash_position', 0)
        if profit_margin > 50 and cash_position < 100000:
            return "High Profitability but Low Cash Position"
        elif profit_margin > 50:
            return "Exceptional Profitability Performance"
        elif cash_position < 0:
            return "Critical Cash Flow Deficit"
        else:
            return "Profitability and Liquidity Analysis"

    def _analyze_profitability_performance(self, profit_margin, cash_position):
        if profit_margin > 70:
            return f"Exceptional profit margin of {profit_margin:.1f}% indicates superior operational efficiency and pricing power."
        elif profit_margin > 30:
            return f"Strong profit margin of {profit_margin:.1f}% demonstrates effective cost management and market positioning."
        elif profit_margin > 10:
            return f"Moderate profit margin of {profit_margin:.1f}% with room for improvement through operational optimization."
        else:
            return f"Below-average profit margin of {profit_margin:.1f}% requires immediate attention to cost structure."

    def _analyze_profitability_impact(self, profit_margin, cash_position):
        if cash_position < 50000:
            return "Limited cash restricts growth opportunities and operational flexibility."
        elif profit_margin > 50:
            return "Strong profitability provides excellent foundation for growth and investment."
        else:
            return "Current profitability levels support sustainable operations with improvement potential."

    def _identify_profitability_driver(self, metrics):
        cogs_ratio = (metrics.get('cogs', 0) / metrics.get('revenue', 1) * 100)
        if cogs_ratio < 15:
            return "Excellent cost control and operational efficiency"
        elif cogs_ratio < 30:
            return "Good cost management with optimization opportunities"
        else:
            return "Cost structure optimization needed"

    def _identify_profitability_factors(self, metrics):
        factors = []
        cogs_ratio = (metrics.get('cogs', 0) / metrics.get('revenue', 1) * 100)
        if cogs_ratio < 20:
            factors.append("Low cost of goods sold")
        overhead_ratio = (metrics.get('overhead_expenses', 0) / metrics.get('revenue', 1) * 100)
        if overhead_ratio < 5:
            factors.append("Lean operational structure")
        if len(factors) == 0:
            factors = ["Cost structure analysis needed", "Operational efficiency opportunities"]
        return "; ".join(factors)

    def _recommend_immediate_profitability_action(self, metrics):
        cash_position = metrics.get('cash_position', 0)
        if cash_position < 50000:
            return "Review accounts receivable and implement cash collection procedures"
        else:
            return "Maintain current operational efficiency and cost controls"

    def _recommend_shortterm_profitability_action(self, metrics):
        return "Implement comprehensive financial dashboard and KPI monitoring system"

    def _calculate_profitability_investment(self, metrics):
        cash_position = metrics.get('cash_position', 0)
        return 5000 if cash_position < 50000 else 0

    def _calculate_profitability_benefit(self, metrics):
        revenue = metrics.get('revenue', 0)
        if revenue > 1000000:
            return f"${revenue * 0.02:,.0f} annual improvement through optimization"
        else:
            return "Enhanced operational visibility and control"

    def _calculate_profitability_roi(self, metrics):
        return "400% estimated ROI within 12 months" if self._calculate_profitability_investment(metrics) > 0 else "Process improvement focus with operational benefits"

    def _generate_profitability_question_1(self, metrics):
        return "What is the current accounts receivable turnover rate?"

    def _generate_profitability_question_2(self, metrics):
        return "What is the average payment period for accounts payable?"

    # Marketing
    def _generate_insight_2_title(self, metrics):
        marketing_expenses = metrics.get('marketing_expenses', 0)
        if marketing_expenses > 200000:
            return "Significant Marketing Spend Requires ROI Analysis"
        elif marketing_expenses > 0:
            return "Marketing Investment Optimization Opportunity"
        else:
            return "Marketing Strategy Development Needed"

    def _analyze_marketing_impact(self, marketing_expenses, revenue):
        if marketing_expenses == 0:
            return "No marketing expenses identified - potential growth opportunity"
        elif marketing_expenses > revenue * 0.15:
            return "High marketing spend requires ROI validation"
        else:
            return "Marketing investment appears proportionate to revenue"

    def _identify_marketing_driver(self, marketing_expenses, revenue):
        return "Marketing expenditure without clear ROI metrics" if marketing_expenses > 0 else "Absence of formal marketing investment"

    def _identify_marketing_factors(self, marketing_expenses):
        if marketing_expenses > 200000:
            return "High marketing expenditure; potential channel inefficiencies; lack of performance tracking"
        else:
            return "Marketing optimization opportunities; need for analytics implementation"

    def _recommend_immediate_marketing_action(self, marketing_expenses):
        return "Implement marketing campaign tracking and analytics" if marketing_expenses > 0 else "Develop comprehensive marketing strategy and budget"

    def _recommend_shortterm_marketing_action(self, marketing_expenses):
        return "Conduct comprehensive ROI analysis of current marketing efforts"

    def _calculate_marketing_investment(self):
        return 5000

    def _calculate_marketing_benefit(self, marketing_expenses):
        if marketing_expenses > 100000:
            return f"${min(marketing_expenses * 0.1, 50000):,.0f} annual savings through optimization"
        else:
            return "Data-driven marketing optimization and improved lead generation"

    def _calculate_marketing_roi(self):
        return "Potential 1000% ROI based on optimization opportunities"

    def _generate_marketing_question_1(self):
        return "What specific marketing channels are utilized and which are most effective?"

    def _generate_marketing_question_2(self):
        return "Are there opportunities to reduce marketing costs while maintaining lead generation?"

    # COGS
    def _generate_insight_3_title(self, metrics):
        cogs_ratio = (metrics.get('cogs', 0) / metrics.get('revenue', 1) * 100)
        if cogs_ratio < 15:
            return "Low Cost of Goods Sold Ratio Suggests Pricing Power"
        elif cogs_ratio < 30:
            return "Moderate COGS Ratio with Optimization Potential"
        else:
            return "High COGS Ratio Requires Cost Management"

    def _analyze_cogs_performance(self, cogs_ratio):
        if cogs_ratio < 15:
            return f"Extremely low COGS ratio of {cogs_ratio:.1f}% indicates strong pricing power and cost control"
        elif cogs_ratio < 30:
            return f"Moderate COGS ratio of {cogs_ratio:.1f}% with optimization opportunities"
        else:
            return f"High COGS ratio of {cogs_ratio:.1f}% suggests need for cost management review"

    def _analyze_cogs_impact(self, cogs_ratio):
        return "Strong competitive advantage and profit margin protection" if cogs_ratio < 15 else "Cost optimization could significantly improve profitability"

    def _identify_cogs_driver(self, cogs_ratio):
        return "Effective cost control and/or high pricing power" if cogs_ratio < 15 else "Cost structure requiring optimization"

    def _identify_cogs_factors(self, metrics):
        cogs_ratio = (metrics.get('cogs', 0) / metrics.get('revenue', 1) * 100)
        if cogs_ratio < 15:
            return "Efficient procurement processes; high-quality products/services; strong market position"
        else:
            return "Supplier negotiations needed; process efficiency opportunities; pricing strategy review"

    def _recommend_immediate_cogs_action(self, cogs_ratio):
        return "Maintain current cost controls and pricing strategies" if cogs_ratio < 15 else "Review supplier contracts and procurement processes"

    def _recommend_shortterm_cogs_action(self, cogs_ratio):
        return "Explore opportunities for further cost reduction without impacting quality" if cogs_ratio < 15 else "Implement comprehensive cost management system"

    def _calculate_cogs_investment(self):
        return 0

    def _calculate_cogs_benefit(self, cogs_ratio):
        return "Maintained competitive advantage and profitability" if cogs_ratio < 15 else "Potential 2-5% margin improvement through optimization"

    def _calculate_cogs_roi(self):
        return "Process improvement focus with margin enhancement benefits"

    def _generate_cogs_question_1(self):
        return "What are the key drivers of the current COGS ratio?"

    def _generate_cogs_question_2(self):
        return "Are there opportunities to optimize supplier relationships and procurement processes?"

    # Overhead
    def _generate_insight_4_title(self, metrics):
        overhead_expenses = metrics.get('overhead_expenses', 0)
        revenue = metrics.get('revenue', 1)
        overhead_ratio = (overhead_expenses / revenue * 100)
        if overhead_ratio < 2:
            return "Minimal Overheads Indicate Efficient Operations"
        elif overhead_ratio < 8:
            return "Moderate Overhead Structure with Optimization Potential"
        else:
            return "High Overhead Costs Require Management Attention"

    def _analyze_overhead_performance(self, overhead_expenses, revenue):
        if overhead_expenses == 0:
            return "No overhead expenses identified in data"
        overhead_ratio = (overhead_expenses / revenue * 100) if revenue > 0 else 0
        if overhead_ratio < 2:
            return f"Very low overhead costs at {overhead_ratio:.1f}% of revenue demonstrate efficient management"
        elif overhead_ratio < 8:
            return f"Moderate overhead ratio of {overhead_ratio:.1f}% with room for optimization"
        else:
            return f"High overhead ratio of {overhead_ratio:.1f}% requires cost management focus"

    def _analyze_overhead_impact(self, overhead_expenses, revenue):
        overhead_ratio = (overhead_expenses / revenue * 100) if revenue > 0 else 0
        return "Maximizes profitability through lean operations" if overhead_ratio < 2 else "Overhead optimization could improve bottom-line performance"

    def _identify_overhead_driver(self, overhead_expenses):
        return "Lean organizational structure and efficient processes" if overhead_expenses < 50000 else "Operational structure requiring efficiency review"

    def _identify_overhead_factors(self, overhead_expenses):
        if overhead_expenses < 50000:
            return "Minimal non-essential spending; effective resource allocation; well-defined processes"
        else:
            return "Process automation opportunities; resource allocation review; overhead categorization needed"

    def _recommend_immediate_overhead_action(self, overhead_expenses):
        return "Maintain current lean operational structure" if overhead_expenses < 50000 else "Conduct comprehensive overhead cost analysis"

    def _recommend_shortterm_overhead_action(self, overhead_expenses):
        return "Regularly review overhead costs to identify optimization opportunities"

    def _calculate_overhead_investment(self):
        return 0

    def _calculate_overhead_benefit(self, overhead_expenses):
        if overhead_expenses > 50000:
            return f"Potential ${overhead_expenses * 0.1:,.0f} annual savings through optimization"
        else:
            return "Maintaining high profitability and operational efficiency"

    def _calculate_overhead_roi(self):
        return "Process optimization with efficiency maintenance focus"

    def _generate_overhead_question_1(self):
        return "Are there opportunities for automation or process improvements to reduce overhead?"

    def _generate_overhead_question_2(self):
        return "What is the breakdown of overhead costs and which areas contribute most?"

    # Data Quality
    def _analyze_data_quality_impact(self, financial_data):
        quality = financial_data['analysis_summary'].get('data_quality', 'Limited')
        return "Comprehensive financial insights enable strategic decision-making" if quality == 'Strong' else "Limited data quality inhibits comprehensive strategic planning"

    # Action Roadmap
    def _generate_immediate_action_1(self, metrics):
        marketing_expenses = metrics.get('marketing_expenses', 0)
        return "Implement marketing campaign tracking and analytics" if marketing_expenses > 0 else "Develop comprehensive marketing strategy"

    def _generate_immediate_action_2(self, metrics):
        cash_position = metrics.get('cash_position', 0)
        return "Review accounts receivable and payable cycles" if cash_position < 100000 else "Optimize cash management and investment strategies"

    def _generate_immediate_action_3(self, metrics):
        return "Improve data collection and reporting processes"

    def _calculate_action_1_cost(self):
        return 5000

    def _calculate_action_1_benefit(self):
        return "Improved marketing ROI and campaign effectiveness"

    def _calculate_action_2_cost(self):
        return 0

    def _calculate_action_2_benefit(self):
        return "Enhanced cash flow management and liquidity"

    def _calculate_action_3_cost(self):
        return 0

    def _calculate_action_3_benefit(self):
        return "Better financial visibility and control"

    def _generate_strategic_action_1(self, metrics):
        return "Implement comprehensive financial management system"

    def _generate_strategic_action_2(self, metrics):
        return "Develop advanced analytics and KPI dashboard"

    def _calculate_strategic_1_investment(self):
        return 10000

    def _calculate_strategic_1_roi(self):
        return "Enhanced decision-making and financial controls"

    def _calculate_strategic_2_investment(self):
        return 5000

    def _calculate_strategic_2_roi(self):
        return "Real-time performance monitoring and optimization"

    # Risk Assessment
    def _identify_risk_1(self, metrics):
        cash_position = metrics.get('cash_position', 0)
        return "Low cash position limits operational flexibility" if cash_position < 50000 else "Market dependency and revenue concentration risk"

    def _identify_risk_2(self, metrics):
        return "Lack of comprehensive financial data and reporting"

    def _identify_risk_3(self, metrics):
        return "Operational scalability and growth management challenges"

    def _calculate_risk_1_impact(self, metrics):
        revenue = metrics.get('revenue', 0)
        return revenue * 0.1

    def _calculate_risk_2_impact(self, metrics):
        return 25000

    def _calculate_risk_3_impact(self):
        return 50000

    def _recommend_risk_1_mitigation(self):
        return "Implement cash flow forecasting and management system"

    def _recommend_risk_2_mitigation(self):
        return "Deploy comprehensive financial reporting and analytics platform"

    def _recommend_risk_3_mitigation(self):
        return "Develop scalable operational processes and systems"

    # Executive Summary
    def _generate_bottom_line(self, metrics, financial_health):
        revenue = metrics.get('revenue', 0)
        profit_margin = (metrics.get('net_income', 0) / revenue * 100) if revenue > 0 else 0
        if profit_margin > 50:
            return f"Company demonstrates exceptional profitability with {profit_margin:.1f}% margin, positioned for strategic growth with enhanced financial management systems."
        elif profit_margin > 20:
            return f"Strong financial performance with {profit_margin:.1f}% profit margin provides foundation for optimization and growth initiatives."
        else:
            return f"Financial performance requires attention with focus on profitability improvement and operational efficiency."

    def _identify_top_priority(self, metrics):
        cash_position = metrics.get('cash_position', 0)
        return "Implement cash flow management and working capital optimization" if cash_position < 50000 else "Deploy comprehensive financial management and analytics system"

    def _calculate_total_investment(self):
        return 15000

    def _calculate_total_expected_benefit(self, metrics):
        revenue = metrics.get('revenue', 0)
        return revenue * 0.05 if revenue > 1000000 else 50000

    def _estimate_timeline(self, metrics):
        return "Expect improvements within 3-6 months after implementing recommendations, full impact within 12 months"

    # ------------------------------------------------------------------
    # 6. HTML & PDF OUTPUT (ORIGINAL LONG METHODS)
    # ------------------------------------------------------------------
    def generate_professional_html(self, analysis_text: str) -> str:
        """Generate professional HTML with much better formatting"""
        if not analysis_text:
            analysis_text = self._generate_fallback_report({})
        html_template = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Financial Insights and Advisory Report</title>
    <style>
        @page {{ size: A4; margin: 15mm; }}
        * {{ margin: 0; padding: 0; box-sizing: border-box; }}
        body {{ font-family: 'Segoe UI', 'Trebuchet MS', Arial, sans-serif; line-height: 1.5; color: #2c3e50; background: #ffffff; font-size: 12px; }}
        .report-container {{ max-width: 210mm; margin: 0 auto; padding: 20px; background: white; }}
        .report-header {{ text-align: center; margin-bottom: 30px; border-bottom: 3px solid #3498db; padding-bottom: 20px; }}
        .main-title {{ font-size: 24px; font-weight: bold; color: #2c3e50; margin-bottom: 10px; letter-spacing: -0.5px; }}
        .report-date {{ font-size: 14px; color: #7f8c8d; margin-bottom: 20px; }}
        .company-header {{ background: linear-gradient(135deg, #3498db, #2980b9); color: white; padding: 20px; border-radius: 8px; margin-bottom: 30px; text-align: center; box-shadow: 0 4px 8px rgba(0,0,0,0.1); }}
        .company-name {{ font-size: 20px; font-weight: bold; margin-bottom: 8px; }}
        .company-details {{ font-size: 12px; opacity: 0.9; }}
        .section {{ margin-bottom: 30px; break-inside: avoid; }}
        .section-header {{ background: #34495e; color: white; padding: 12px 20px; font-size: 16px; font-weight: bold; margin-bottom: 20px; border-radius: 6px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); }}
        .executive-overview {{ background: #f8f9fa; border: 1px solid #dee2e6; border-left: 4px solid #3498db; padding: 20px; margin-bottom: 20px; border-radius: 6px; }}
        .financial-health {{ font-weight: bold; font-size: 14px; padding: 8px 15px; border-radius: 5px; margin-bottom: 15px; display: inline-block; border: 2px solid transparent; }}
        .health-excellent {{ background: #d4edda; color: #155724; border-color: #28a745; }}
        .health-strong {{ background: #d1ecf1; color: #0c5460; border-color: #17a2b8; }}
        .health-average {{ background: #fff3cd; color: #856404; border-color: #ffc107; }}
        .health-concerning {{ background: #f8d7da; color: #721c24; border-color: #dc3545; }}
        .primary-finding {{ background: #fff3cd; border-left: 4px solid #ffc107; padding: 15px; margin: 15px 0; border-radius: 6px; font-weight: 500; line-height: 1.6; }}
        .metrics-table {{ width: 100%; border-collapse: collapse; margin: 15px 0; background: white; border: 1px solid #dee2e6; border-radius: 6px; overflow: hidden; box-shadow: 0 2px 4px rgba(0,0,0,0.05); }}
        .metrics-table th {{ background: #3498db; color: white; padding: 12px 15px; text-align: left; font-weight: bold; font-size: 13px; }}
        .metrics-table td {{ padding: 12px 15px; border-bottom: 1px solid #dee2e6; font-size: 12px; }}
        .metrics-table tr:nth-child(even) td {{ background: #f8f9fa; }}
        .metrics-table tr:hover td {{ background: #e3f2fd; }}
        .insight-card {{ background: white; border: 1px solid #dee2e6; border-left: 4px solid #3498db; padding: 20px; margin-bottom: 25px; border-radius: 6px; box-shadow: 0 2px 8px rgba(0,0,0,0.08); break-inside: avoid; }}
        .insight-title {{ font-size: 16px; font-weight: bold; color: #2c3e50; margin-bottom: 15px; border-bottom: 2px solid #e9ecef; padding-bottom: 8px; display: flex; align-items: center; gap: 8px; }}
        .insight-icon {{ font-size: 18px; color: #3498db; }}
        .insight-section {{ margin: 15px 0; }}
        .insight-section h4 {{ background: #e8f4fd; color: #2c3e50; padding: 8px 12px; margin: 12px 0 8px 0; font-weight: bold; border-radius: 4px; font-size: 13px; border-left: 3px solid #3498db; }}
        .insight-section ul {{ margin: 8px 0; padding-left: 20px; }}
        .insight-section li {{ margin: 5px 0; line-height: 1.5; font-size: 12px; }}
        .insight-section p {{ margin: 8px 0; line-height: 1.5; font-size: 12px; }}
        .forecast-table {{ width: 100%; border-collapse: collapse; margin: 15px 0; background: white; border: 1px solid #dee2e6; border-radius: 6px; overflow: hidden; }}
        .forecast-table th {{ background: #34495e; color: white; padding: 12px 15px; text-align: left; font-weight: bold; font-size: 13px; }}
        .forecast-table td {{ padding: 10px 15px; border-bottom: 1px solid #dee2e6; font-size: 12px; }}
        .forecast-table tr:nth-child(even) td {{ background: #f8f9fa; }}
        .action-section {{ background: #f8f9fa; border: 1px solid #dee2e6; border-radius: 6px; padding: 20px; margin: 15px 0; }}
        .action-section h4 {{ color: #2c3e50; margin-bottom: 10px; font-size: 14px; font-weight: bold; border-bottom: 1px solid #dee2e6; padding-bottom: 5px; }}
        .action-item {{ background: white; border-left: 4px solid #28a745; padding: 12px 15px; margin: 8px 0; border-radius: 4px; font-size: 12px; line-height: 1.5; }}
        .risk-section {{ background: #fff5f5; border: 1px solid #f8d7da; border-radius: 6px; padding: 20px; margin: 15px 0; }}
        .risk-item {{ background: white; border-left: 4px solid #dc3545; padding: 12px 15px; margin: 8px 0; border-radius: 4px; }}
        .risk-item h5 {{ color: #721c24; margin-bottom: 5px; font-weight: bold; font-size: 13px; }}
        .risk-item p {{ font-size: 12px; line-height: 1.4; margin: 0; }}
        .summary-box {{ background: linear-gradient(135deg, #f8f9fa, #e9ecef); border: 2px solid #3498db; padding: 25px; border-radius: 8px; margin-top: 30px; box-shadow: 0 4px 12px rgba(0,0,0,0.1); }}
        .summary-box h3 {{ color: #2c3e50; margin-bottom: 15px; font-size: 18px; font-weight: bold; border-bottom: 2px solid #3498db; padding-bottom: 8px; }}
        .summary-item {{ margin: 10px 0; font-size: 13px; line-height: 1.5; }}
        .summary-item strong {{ color: #2c3e50; font-weight: bold; }}
        .text-center {{ text-align: center; }}
        .text-right {{ text-align: right; }}
        .mt-10 {{ margin-top: 10px; }}
        .mb-10 {{ margin-bottom: 10px; }}
        .bold {{ font-weight: bold; }}
        @media print {{
            body {{ font-size: 11px; line-height: 1.4; }}
            .report-container {{ padding: 0; }}
            .section {{ margin-bottom: 20px; }}
            .insight-card {{ margin-bottom: 15px; padding: 15px; box-shadow: none; border: 1px solid #dee2e6; }}
            .main-title {{ font-size: 20px; }}
            .company-name {{ font-size: 16px; }}
            .section-header {{ font-size: 14px; padding: 8px 15px; }}
        }}
        @media (max-width: 768px) {{
            .report-container {{ padding: 15px; }}
            .metrics-table, .forecast-table {{ font-size: 11px; }}
            .metrics-table th, .metrics-table td, .forecast-table th, .forecast-table td {{ padding: 8px 10px; }}
        }}
    </style>
</head>
<body>
    <div class="report-container">
        {self._convert_analysis_to_professional_html(analysis_text)}
    </div>
</body>
</html>"""
        return html_template

    def _convert_analysis_to_professional_html(self, analysis_text: str) -> str:
        """Convert analysis text to professional HTML structure"""
        if not analysis_text:
            return "<p>No analysis content available</p>"
        try:
            lines = analysis_text.split('\n')
            html_content = []
            current_section = ""
            in_insight = False
            in_table = False
            for i, line in enumerate(lines):
                line = line.strip()
                if not line:
                    continue
                if line.startswith('# '):
                    title = line[2:].strip()
                    html_content.append(f'''
                    <div class="report-header">
                        <h1 class="main-title">{title}</h1>
                    </div>
                    ''')
                elif line.startswith('As of ') or 'Reporting Period:' in line:
                    html_content.append(f'<div class="report-date">{line}</div>')
                elif line.startswith('## ') and not line.startswith('## EXECUTIVE') and not line.startswith('## Insights'):
                    company_info = line[3:].strip()
                    html_content.append(f'''
                    <div class="company-header">
                        <div class="company-name">{company_info}</div>
                        <div class="company-details">Comprehensive Financial Analysis Report</div>
                    </div>
                    ''')
                elif line.startswith('## '):
                    section = line[3:].strip()
                    current_section = section.lower()
                    html_content.append(f'''
                    <div class="section">
                        <div class="section-header">{section}</div>
                    ''')
                    if section == "EXECUTIVE OVERVIEW":
                        html_content.append('<div class="executive-overview">')
                elif line.startswith('### ') and 'Insight' in line:
                    insight_title = line[4:].strip()
                    if in_insight:
                        html_content.append('</div>')
                    insight_parts = insight_title.split(': ', 1)
                    insight_num = insight_parts[0] if len(insight_parts) > 1 else insight_title
                    insight_desc = insight_parts[1] if len(insight_parts) > 1 else ""
                    html_content.append(f'''
                    <div class="insight-card">
                        <div class="insight-title">
                            <span class="insight-icon">💡</span>
                            {insight_num}: {insight_desc}
                        </div>
                    ''')
                    in_insight = True
                elif line.startswith('**') and line.endswith('**'):
                    section_name = line[2:-2].strip()
                    html_content.append(f'<div class="insight-section"><h4>{section_name}</h4>')
                elif line.startswith('**Financial Health**:'):
                    health = line.split(': ')[1].strip()
                    health_class = f"health-{health.lower().replace(' ', '-')}"
                    html_content.append(f'<div class="financial-health {health_class}">Financial Health: {health}</div>')
                elif line.startswith('**Primary Finding**:'):
                    finding = line.split(': ', 1)[1].strip() if ': ' in line else "Analysis in progress"
                    html_content.append(f'<div class="primary-finding"><strong>Primary Finding:</strong> {finding}</div>')
                elif '|' in line and not in_table and '**' in line:
                    in_table = True
                    table_headers = [cell.strip().replace('**', '') for cell in line.split('|') if cell.strip()]
                    if 'forecast' in current_section or 'scenario' in line.lower():
                        html_content.append('<table class="forecast-table">')
                    else:
                        html_content.append('<table class="metrics-table">')
                    html_content.append('<thead><tr>')
                    for header in table_headers:
                        if header and header != '---':
                            html_content.append(f'<th>{header}</th>')
                    html_content.append('</tr></thead><tbody>')
                elif '|' in line and in_table:
                    if '---' not in line:
                        cells = [cell.strip() for cell in line.split('|') if cell.strip()]
                        if cells:
                            html_content.append('<tr>')
                            for cell in cells:
                                html_content.append(f'<td>{cell}</td>')
                            html_content.append('</tr>')
                elif line.startswith('- ') or line.startswith('• '):
                    item = line[2:].strip()
                    html_content.append(f'<ul><li>{item}</li></ul>')
                elif line.startswith(('1. ', '2. ', '3. ')):
                    item = line[3:].strip()
                    if 'action' in current_section.lower() or 'roadmap' in current_section.lower():
                        html_content.append(f'<div class="action-item">{item}</div>')
                    else:
                        html_content.append(f'<ol><li>{item}</li></ol>')
                elif current_section == 'risk assessment' and line and not line.startswith(('**', '#', '|')):
                    if ':' in line and 'impact' in line.lower():
                        parts = line.split(' - Impact:', 1)
                        risk_title = parts[0].strip()
                        risk_details = parts[1] if len(parts) > 1 else ""
                        html_content.append(f'''
                        <div class="risk-item">
                            <h5>{risk_title}</h5>
                            <p>Impact: {risk_details}</p>
                        </div>
                        ''')
                    else:
                        html_content.append(f'<p>{line}</p>')
                else:
                    if in_table and '|' not in line:
                        html_content.append('</tbody></table>')
                        in_table = False
                    if line and not line.startswith('---'):
                        line = line.replace('**', '<strong>', 1).replace('**', '</strong>', 1)
                        if current_section == 'executive summary':
                            if line.startswith('**Bottom Line**:'):
                                content = line.replace('**Bottom Line**:', '<strong>Bottom Line:</strong>')
                                html_content.append(f'<div class="summary-item">{content}</div>')
                            elif line.startswith('**Priority**:'):
                                content = line.replace('**Priority**:', '<strong>Priority:</strong>')
                                html_content.append(f'<div class="summary-item">{content}</div>')
                            elif line.startswith('**Investment**:'):
                                content = line.replace('**Investment**:', '<strong>Investment:</strong>')
                                html_content.append(f'<div class="summary-item">{content}</div>')
                            elif line.startswith('**Expected Benefit**:'):
                                content = line.replace('**Expected Benefit**:', '<strong>Expected Benefit:</strong>')
                                html_content.append(f'<div class="summary-item">{content}</div>')
                            elif line.startswith('**Timeline**:'):
                                content = line.replace('**Timeline**:', '<strong>Timeline:</strong>')
                                html_content.append(f'<div class="summary-item">{content}</div>')
                            else:
                                html_content.append(f'<p>{line}</p>')
                        else:
                            html_content.append(f'<p>{line}</p>')
            if in_insight:
                html_content.append('</div>')
            if in_table:
                html_content.append('</tbody></table>')
            html_content.append('</div>')
            html_content_str = '\n'.join(html_content)
            if 'EXECUTIVE SUMMARY' in html_content_str:
                html_content_str = html_content_str.replace(
                    '<div class="section-header">EXECUTIVE SUMMARY</div>',
                    '<div class="section-header">EXECUTIVE SUMMARY</div><div class="summary-box">'
                )
                html_content_str = html_content_str.replace('</div>', '</div></div>', -1)
            return html_content_str
        except Exception as e:
            logger.error(f"Error converting analysis to HTML: {e}")
            return f"<p>Error processing analysis content: {str(e)}</p>"

    def convert_to_pdf(self, html_content: str) -> str:
        """Convert HTML to PDF using PDF.co API"""
        if not self.PDFCO_API_KEY:
            logger.warning("No PDF.co API key provided")
            return ""
        try:
            url = "https://api.pdf.co/v1/pdf/convert/from/html"
            headers = {
                "x-api-key": self.PDFCO_API_KEY,
                "Content-Type": "application/json"
            }
            payload = {
                "html": html_content,
                "name": "financial-insights-report.pdf",
                "margins": "10mm",
                "paperSize": "A4",
                "orientation": "portrait",
                "printBackground": True,
                "displayHeaderFooter": False,
                "mediaType": "print"
            }
            response = requests.post(url, headers=headers, json=payload, timeout=60)
            response.raise_for_status()
            result = response.json()
            if result.get("error"):
                raise Exception(f"PDF.co error: {result.get('message')}")
            pdf_url = result.get("url")
            logger.info(f"PDF generated successfully: {pdf_url}")
            return pdf_url
        except Exception as e:
            logger.error(f"PDF conversion error: {e}")
            return ""

    # ------------------------------------------------------------------
    # 7. TOP-LEVEL PIPELINE
    # ------------------------------------------------------------------
    def process_financial_report(self, file_paths: Dict[str, str]) -> Tuple[str, str]:
        """Complete processing pipeline for financial report generation with error handling"""
        logger.info("Starting Enhanced Financial Report Generation Pipeline...")
        try:
            print("\n🚀 STEP 1: Processing Excel files...")
            financial_data = self.process_excel_data(file_paths)
            if not financial_data:
                raise Exception("Failed to process Excel data")
            print("\n📊 STEP 2: Generating professional financial analysis...")
            analysis_text = self.generate_professional_analysis(financial_data)
            if not analysis_text:
                raise Exception("Failed to generate analysis text")
            print("\n🎨 STEP 3: Converting to professional HTML format...")
            html_content = self.generate_professional_html(analysis_text)
            if not html_content:
                raise Exception("Failed to generate HTML content")
            print("\n📑 STEP 4: Converting to PDF...")
            pdf_url = ""
            try:
                pdf_url = self.convert_to_pdf(html_content)
            except Exception as pdf_error:
                logger.warning(f"PDF conversion failed: {pdf_error}")
            print("\n✅ FINANCIAL REPORT GENERATION COMPLETE!")
            try:
                output_file = "financial_insights_report.html"
                with open(output_file, "w", encoding="utf-8") as f:
                    f.write(html_content)
                logger.info(f"HTML report saved: {output_file}")
            except Exception as save_error:
                logger.warning(f"Could not save HTML file: {save_error}")
            return html_content, pdf_url
        except Exception as e:
            logger.error(f"Error in processing pipeline: {e}")
            try:
                print("\n🔄 Generating fallback report...")
                fallback_data = self._generate_fallback_data()
                if financial_data and 'metrics' in financial_data:
                    fallback_data.update({
                        'company_name': financial_data.get('company_name', '[Company Name Here]'),
                        'metrics': financial_data.get('metrics', fallback_data['metrics']),
                        'analysis_summary': financial_data.get('analysis_summary', fallback_data['analysis_summary'])
                    })
                fallback_analysis = self.generate_professional_analysis(fallback_data)
                fallback_html = self.generate_professional_html(fallback_analysis)
                fallback_pdf = ""
                try:
                    if self.PDFCO_API_KEY:
                        fallback_pdf = self.convert_to_pdf(fallback_html)
                except:
                    pass
                return fallback_html, fallback_pdf
            except Exception as fallback_error:
                logger.error(f"Fallback generation failed: {fallback_error}")
                basic_html = self._generate_basic_html_report()
                return basic_html, ""

    def _generate_basic_html_report(self) -> str:
        """Generate a basic HTML report when all else fails"""
        current_date = datetime.now().strftime('%B %d, %Y')
        current_time = datetime.now().strftime('%I:%M %p')
        return f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Financial Report</title>
    <style>
        body {{ font-family: Arial, sans-serif; line-height: 1.6; color: #333; max-width: 800px; margin: 0 auto; padding: 20px; }}
        .header {{ background: #2c5aa0; color: white; padding: 20px; text-align: center; border-radius: 8px; margin-bottom: 20px; }}
    </style>
</head>
<body>
    <div class="header">
        <h1>Financial Insights and Advisory Report</h1>
        <p>Generated on: {current_date} ({current_time})</p>
    </div>
    <div class="section">
        <h2>[Company Name Here]</h2>
        <p>Financial analysis report generated successfully.</p>
    </div>
</body>
</html>"""

    def _generate_fallback_data(self) -> Dict:
        """Generate fallback data for testing"""
        return {
            'company_name': '[Company Name Here]',
            'period': 'March 2024 - February 2025',
            'current_date': datetime.now().strftime('%B %d, %Y'),
            'current_time': datetime.now().strftime('%I:%M %p'),
            'report_date': f"As of {datetime.now().strftime('%B %d, %Y')}",
            'metrics': {
                'revenue': 0,
                'gross_profit': 0,
                'net_income': 0,
                'cash_position': 0,
                'total_expenses': 0,
                'marketing_expenses': 0,
                'overhead_expenses': 0
            },
            'analysis_summary': {
                'data_quality': 'Limited',
                'metrics_extracted': 0
            }
        }

    def validate_api_keys(self) -> Dict[str, bool]:
        """Validate API keys and return status"""
        status = {
            'gemini_configured': False,
            'pdfco_configured': False,
            'gemini_working': False,
            'pdfco_working': False
        }
        if self.GEMINI_API_KEY and self.model:
            status['gemini_configured'] = True
            try:
                test_response = self.model.generate_content("Test message. Respond with 'OK' if working.")
                if test_response and test_response.text:
                    status['gemini_working'] = True
                    logger.info("Gemini AI is working correctly")
            except Exception as e:
                logger.warning(f"Gemini AI test failed: {e}")
        if self.PDFCO_API_KEY:
            status['pdfco_configured'] = True
        return status


# ------------------------------------------------------------------
# 8. CLI ENTRY POINT
# ------------------------------------------------------------------
def main():
    print("\n🎯 SANDBOX-TRAINED FINANCIAL REPORT GENERATOR")
    print("=" * 70)
    generator = FinancialReportGenerator()
    api_status = generator.validate_api_keys()
    print("🔧 API Configuration Status:")
    print(f"  Gemini AI: {'✅ Working' if api_status['gemini_working'] else '❌ Not configured'}")
    print(f"  PDF.co: {'✅ Configured' if api_status['pdfco_configured'] else '❌ Not configured'}")
    print()
    try:
        from pathlib import Path
        files = {p.stem: str(p) for p in Path.cwd().glob("*.xlsx")}
        if not files:
            print("❌ No Excel files found in current folder.")
            return
        print("📁 Files detected:", list(files.keys()))
        html, pdf = generator.process_financial_report(files)
        print("\n🏆 FINANCIAL REPORT COMPLETED!")
        print("=" * 70)
        print(f"📄 HTML Report: financial_insights_report.html")
        if pdf:
                    print("📁 Files detected:", list(files.keys()))
        html, pdf = generator.process_financial_report(files)
        print("\n🏆 FINANCIAL REPORT COMPLETED!")
        print("=" * 70)
        print(f"📄 HTML Report: financial_insights_report.html")
        if pdf:
            print(f"📑 PDF Download: {pdf}")
        else:
            print("📑 PDF: Not generated (API key needed)")
        print("\n✨ Features:")
        print("  ✅ Sandbox-trained label recognition")
        print("  ✅ Professional HTML + optional PDF")
        print("  ✅ Dynamic insights based on your data")
        print("  ✅ Executive-ready formatting")
        if os.path.exists("financial_insights_report.html"):
            file_size = os.path.getsize("financial_insights_report.html")
            print(f"\n📊 HTML File Size: {file_size:,} bytes")
        print("\n🎉 Success! Your professional financial report is ready.")
    except Exception as e:
        print(f"❌ Error: {e}")
        print("\n🔧 Troubleshooting:")
        print("1. Ensure Excel files contain financial data")
        print("2. Verify API keys are valid")
        print("3. Check file permissions and paths")
        print("4. Review error logs for specific issues")


if __name__ == "__main__":
    main()
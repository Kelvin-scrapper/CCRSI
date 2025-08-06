#!/usr/bin/env python3
"""
CCRSI Data Extraction Script - Monthly Only Version
Extracts CoStar Commercial Repeat-Sale Indices data from Excel files
Maps data according to runbook specifications with exact formatting
Handles ONLY Monthly data (19 metrics from 5 sheets)

Based on detailed analysis of CCRSI file structure:
- Monthly data: 19 metrics from 5 sheets (U.S. EW & VW, TransactionActivity, etc.)
- Two-header format: Row 1 = COSTAR codes, Row 2 = descriptions
- Time formats: Monthly = YYYY-MM
"""

import pandas as pd
import numpy as np
from pathlib import Path
import logging
from typing import Dict, List, Any, Optional, Tuple, Union
from datetime import datetime, date
import re
import sys
import argparse

# Setup logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class CCRSIDataExtractor:
    """Monthly-only CCRSI data extractor based on verified file analysis"""
    
    def __init__(self):
        self.setup_mappings()
        self.extracted_data = {}
        self.header_locations = {}
        self.data_start_locations = {}
        
    def setup_mappings(self):
        """Setup verified mappings from detailed file analysis"""
        
        # Monthly mapping (19 metrics) - based on our analysis of processed file columns B-T
        self.monthly_mapping = [
            {"code": "USA.COSTAR.USEWVW.USCVW.M", "sheet": "U.S. EW & VW", "column": "U.S. Composite - Value Weighted", "source_col": "R"},
            {"code": "USA.COSTAR.TA.USGCDPC.M", "sheet": "TransactionActivity", "column": "U.S. Composite Pair Volume", "source_col": ""},
            {"code": "USA.COSTAR.USEWBS.USIG.M", "sheet": "U.S. EW - By Segment", "column": "U.S. Investment Grade", "source_col": ""},
            {"code": "USA.COSTAR.USEWBS.USGC.M", "sheet": "U.S. EW - By Segment", "column": "U.S. General Commercial", "source_col": ""},
            {"code": "USA.COSTAR.USEWVW.USC.M", "sheet": "U.S. EW & VW", "column": "U.S. Composite", "source_col": "M"},
            {"code": "USA.COSTAR.TA.USGCPV.M", "sheet": "TransactionActivity", "column": "U.S. Investment Grade Distress Pair Count", "source_col": ""},
            {"code": "USA.COSTAR.USVWBS.USMFVW.M", "sheet": "U.S. VW - By Segment", "column": "U.S. MultiFamily -  Value Weighted", "source_col": ""},
            {"code": "USA.COSTAR.TA.USGCPC.M", "sheet": "TransactionActivity", "column": "U.S. General Commercial Pair Count", "source_col": ""},
            {"code": "USA.COSTAR.TA.USIGDP.M", "sheet": "TransactionActivity", "column": "U.S. Investment Grade Distress Pair %", "source_col": ""},
            {"code": "USA.COSTAR.NND.USIG.M", "sheet": "National-NonDistress", "column": "U.S. Investment Grade", "source_col": ""},
            {"code": "USA.COSTAR.TA.USCPC.M", "sheet": "TransactionActivity", "column": "U.S. Composite Pair Count", "source_col": ""},
            {"code": "USA.COSTAR.USEWBS.USC.M", "sheet": "U.S. EW - By Segment", "column": "U.S. Composite", "source_col": ""},
            {"code": "USA.COSTAR.TA.USGCDP.M", "sheet": "TransactionActivity", "column": "U.S. General Commercial Distress Pair %", "source_col": ""},
            {"code": "USA.COSTAR.NND.USC.M", "sheet": "National-NonDistress", "column": "U.S. Composite", "source_col": ""},
            {"code": "USA.COSTAR.USVWBS.USCEMFVW.M", "sheet": "U.S. VW - By Segment", "column": "U.S. Composite Excluding MultiFamily -  Value Weighted", "source_col": ""},
            {"code": "USA.COSTAR.TA.USIGPC.M", "sheet": "TransactionActivity", "column": "U.S. Investment Grade Pair Count", "source_col": ""},
            {"code": "USA.COSTAR.TA.USIGPV.M", "sheet": "TransactionActivity", "column": "U.S. General Commercial Distress Pair Count", "source_col": ""},
            {"code": "USA.COSTAR.TA.USCPV.M", "sheet": "TransactionActivity", "column": "U.S. General Commercial Pair Volume", "source_col": ""},
            {"code": "USA.COSTAR.TA.USIGDPC.M", "sheet": "TransactionActivity", "column": "U.S. Investment Grade Pair Volume", "source_col": ""}
        ]
        
        # Special location mapping for known sheets (from our analysis)
        self.known_locations = {
            "U.S. EW & VW": {
                "header_row": 4,  # Row 5 (0-indexed)
                "data_start_row": 5,  # Row 6 (0-indexed) 
                "period_cols": [11, 16],  # Columns L and Q
                "data_cols": {"U.S. Composite": 12, "U.S. Composite - Value Weighted": 17}  # Columns M and R
            },
            "TransactionActivity": {
                "header_row": -1,  # Need to find dynamically
                "data_start_row": -1,
                "period_cols": [],
                "data_cols": {}
            },
            "U.S. EW - By Segment": {
                "header_row": -1,
                "data_start_row": -1, 
                "period_cols": [],
                "data_cols": {}
            },
            "U.S. VW - By Segment": {
                "header_row": -1,
                "data_start_row": -1,
                "period_cols": [],
                "data_cols": {}
            },
            "National-NonDistress": {
                "header_row": -1,
                "data_start_row": -1,
                "period_cols": [],
                "data_cols": {}
            }
        }
    
    def extract_data(self, file_path: str) -> Dict[str, Any]:
        """Main data extraction method"""
        logger.info(f"🚀 Starting CCRSI monthly data extraction from {Path(file_path).name}")
        
        if not Path(file_path).exists():
            return {"success": False, "error": f"File not found: {file_path}"}
        
        try:
            # Load Excel file and get sheet names
            excel_file = pd.ExcelFile(file_path)
            logger.info(f"📊 Found {len(excel_file.sheet_names)} sheets: {', '.join(excel_file.sheet_names)}")
            
            # Analyze sheet structures
            sheet_analysis = self.analyze_all_sheets(excel_file)
            
            extracted_data = {
                "monthly": None,
                "metadata": {
                    "source_file": file_path,
                    "extraction_date": datetime.now().isoformat(),
                    "sheets_found": excel_file.sheet_names,
                    "sheet_analysis": sheet_analysis
                }
            }
            
            # Extract monthly data
            logger.info("📈 Extracting monthly data...")
            monthly_result = self.extract_mapped_data(excel_file, self.monthly_mapping, 'monthly')
            extracted_data["monthly"] = monthly_result
            
            excel_file.close()
            return {"success": True, "data": extracted_data}
            
        except Exception as e:
            logger.error(f"❌ Extraction failed: {e}")
            return {"success": False, "error": str(e)}
    
    def analyze_all_sheets(self, excel_file: pd.ExcelFile) -> Dict[str, Dict]:
        """Analyze structure of all sheets"""
        analysis = {}
        
        for sheet_name in excel_file.sheet_names:
            logger.debug(f"🔍 Analyzing sheet: {sheet_name}")
            
            try:
                # Load sheet without headers to see raw structure
                df = pd.read_excel(excel_file, sheet_name=sheet_name, header=None)
                
                sheet_info = {
                    "shape": df.shape,
                    "header_row": self.find_header_row(df),
                    "data_start_row": -1,
                    "period_columns": [],
                    "data_columns": {},
                    "sample_data": {}
                }
                
                # Find data start row and columns
                if sheet_info["header_row"] != -1:
                    sheet_info["data_start_row"] = sheet_info["header_row"] + 1
                    sheet_info["period_columns"] = self.find_period_columns(df, sheet_info["header_row"])
                    sheet_info["data_columns"] = self.find_data_columns(df, sheet_info["header_row"])
                
                # Get sample data for verification
                if sheet_info["data_start_row"] != -1:
                    sample_rows = min(5, df.shape[0] - sheet_info["data_start_row"])
                    if sample_rows > 0:
                        sample_data = df.iloc[sheet_info["data_start_row"]:sheet_info["data_start_row"] + sample_rows].to_dict('records')
                        sheet_info["sample_data"] = sample_data[:3]  # First 3 rows
                
                analysis[sheet_name] = sheet_info
                logger.debug(f"✅ {sheet_name}: header_row={sheet_info['header_row']}, data_start={sheet_info['data_start_row']}")
                
            except Exception as e:
                logger.warning(f"⚠️  Could not analyze sheet {sheet_name}: {e}")
                analysis[sheet_name] = {"error": str(e)}
        
        return analysis
    
    def find_header_row(self, df: pd.DataFrame) -> int:
        """Find the header row (typically around row 5, but row 0 for TransactionActivity)"""
        header_keywords = [
            'Period', 'Composite', 'Investment Grade', 'General Commercial',
            'MultiFamily', 'Value Weighted', 'Equal', 'Distress', 'Pair Count',
            'Office', 'Retail', 'Industrial', 'Northeast', 'South', 'Midwest', 'West',
            'Month'  # For TransactionActivity sheet
        ]
        
        # Check row 0 first (for TransactionActivity)
        if len(df) > 0:
            row_data = df.iloc[0]
            header_count = 0
            for cell_value in row_data:
                if pd.notna(cell_value) and isinstance(cell_value, str):
                    if any(keyword in cell_value for keyword in header_keywords):
                        header_count += 1
            
            # If we found multiple headers at row 0, use it
            if header_count >= 3:
                return 0
        
        # Otherwise check rows 3-10 for headers
        for row_idx in range(3, min(11, len(df))):
            header_count = 0
            row_data = df.iloc[row_idx]
            
            for cell_value in row_data:
                if pd.notna(cell_value) and isinstance(cell_value, str):
                    if any(keyword in cell_value for keyword in header_keywords):
                        header_count += 1
            
            # If we found multiple headers, this is likely the header row
            if header_count >= 3:
                return row_idx
        
        return -1
    
    def find_period_columns(self, df: pd.DataFrame, header_row: int) -> List[int]:
        """Find columns containing 'Period' or 'Month' in header"""
        period_columns = []
        
        if header_row >= 0 and header_row < len(df):
            row_data = df.iloc[header_row]
            for col_idx, cell_value in enumerate(row_data):
                if pd.notna(cell_value) and isinstance(cell_value, str):
                    if 'Period' in cell_value or 'Month' in cell_value:
                        period_columns.append(col_idx)
        
        return period_columns
    
    def find_data_columns(self, df: pd.DataFrame, header_row: int) -> Dict[str, int]:
        """Find data columns by header names, preferring earlier columns for duplicates"""
        data_columns = {}
        
        if header_row >= 0 and header_row < len(df):
            row_data = df.iloc[header_row]
            for col_idx, cell_value in enumerate(row_data):
                if pd.notna(cell_value) and isinstance(cell_value, str):
                    clean_header = str(cell_value).strip()
                    
                    # Only store if not already found (prefer earlier columns)
                    if clean_header not in data_columns:
                        data_columns[clean_header] = col_idx
        
        return data_columns
    
    def extract_mapped_data(self, excel_file: pd.ExcelFile, mapping: List[Dict], frequency: str) -> Dict[str, Any]:
        """Extract data according to mapping specifications"""
        logger.info(f"🔄 Processing {len(mapping)} {frequency} mappings...")
        
        time_series_data = {}
        processing_summary = {"successful": 0, "failed": 0, "warnings": []}
        
        # Process each mapping
        for i, mapping_item in enumerate(mapping, 1):
            sheet_name = mapping_item["sheet"]
            target_column = mapping_item["column"]
            code = mapping_item["code"]
            
            logger.debug(f"Processing {i}/{len(mapping)}: {code}")
            
            try:
                # Check if sheet exists
                if sheet_name not in excel_file.sheet_names:
                    processing_summary["warnings"].append(f"Sheet '{sheet_name}' not found for {code}")
                    processing_summary["failed"] += 1
                    continue
                
                # Load sheet
                df = pd.read_excel(excel_file, sheet_name=sheet_name, header=None)
                
                # Get analysis for this sheet
                sheet_analysis = self.analyze_all_sheets(excel_file).get(sheet_name, {})
                
                # Extract column data
                column_data = self.extract_column_data(df, sheet_analysis, target_column, frequency)
                
                if column_data:
                    time_series_data[code] = column_data
                    processing_summary["successful"] += 1
                    logger.debug(f"✅ {code}: {len(column_data)} data points")
                else:
                    processing_summary["warnings"].append(f"No data found for {code} in {sheet_name}")
                    processing_summary["failed"] += 1
                
            except Exception as e:
                processing_summary["warnings"].append(f"Error processing {code}: {str(e)}")
                processing_summary["failed"] += 1
                logger.warning(f"⚠️  Error processing {code}: {e}")
        
        # Combine time series data
        result = self.combine_time_series(time_series_data, mapping, frequency)
        result["processing_summary"] = processing_summary
        
        logger.info(f"✅ {frequency.title()} extraction: {processing_summary['successful']} successful, {processing_summary['failed']} failed")
        
        return result
    
    def extract_column_data(self, df: pd.DataFrame, sheet_analysis: Dict, target_column: str, frequency: str) -> Dict[str, Union[float, int]]:
        """Extract data from specific column"""
        column_data = {}
        
        try:
            header_row = sheet_analysis.get("header_row", -1)
            if header_row == -1:
                return column_data
            
            data_columns = sheet_analysis.get("data_columns", {})
            period_columns = sheet_analysis.get("period_columns", [])
            
            # Find target column index - prioritize exact matches
            target_col_idx = -1
            best_match_score = 0
            
            for header_name, col_idx in data_columns.items():
                # Calculate match score
                score = 0
                
                # Exact match gets highest score
                if target_column.lower().strip() == header_name.lower().strip():
                    score = 100
                # Target contains header (exact substring)
                elif target_column.lower() in header_name.lower():
                    score = 80
                # Header contains target (exact substring)  
                elif header_name.lower() in target_column.lower():
                    score = 60
                # Fuzzy match
                elif self.fuzzy_match_column(target_column, header_name):
                    score = 40
                
                # Use the best match, preferring earlier columns for same score
                if score > best_match_score or (score == best_match_score and score > 0 and col_idx < target_col_idx):
                    best_match_score = score
                    target_col_idx = col_idx
            
            if target_col_idx == -1 or not period_columns:
                return column_data
            
            # Choose the correct period column based on data column location
            # For U.S. EW & VW sheet: use period column closest to data column
            if len(period_columns) > 1:
                # Find period column closest to target data column
                closest_period_col = period_columns[0]
                min_distance = abs(target_col_idx - period_columns[0])
                
                for period_col in period_columns[1:]:
                    distance = abs(target_col_idx - period_col)
                    if distance < min_distance:
                        min_distance = distance
                        closest_period_col = period_col
                
                period_col_idx = closest_period_col
            else:
                period_col_idx = period_columns[0]
            data_start_row = header_row + 1
            
            # Extract data
            for row_idx in range(data_start_row, len(df)):
                try:
                    period_value = df.iloc[row_idx, period_col_idx]
                    data_value = df.iloc[row_idx, target_col_idx]
                    
                    if pd.notna(period_value) and pd.notna(data_value):
                        # Format period
                        formatted_period = self.format_period(period_value, frequency)
                        if formatted_period:
                            # Ensure numeric data
                            if isinstance(data_value, (int, float)):
                                # Convert percentage columns (multiply by 100)
                                if '%' in target_column:
                                    column_data[formatted_period] = data_value * 100
                                else:
                                    column_data[formatted_period] = data_value
                            elif isinstance(data_value, str):
                                try:
                                    numeric_value = float(data_value.replace(',', ''))
                                    # Convert percentage columns (multiply by 100)
                                    if '%' in target_column:
                                        numeric_value *= 100
                                    column_data[formatted_period] = numeric_value
                                except:
                                    pass  # Skip non-numeric values
                
                except (IndexError, KeyError):
                    continue  # Skip problematic rows
        
        except Exception as e:
            logger.debug(f"Error extracting {target_column}: {e}")
        
        return column_data
    
    def fuzzy_match_column(self, target: str, header: str) -> bool:
        """Fuzzy matching for column headers"""
        target_clean = re.sub(r'[^a-zA-Z0-9\s]', '', target.lower())
        header_clean = re.sub(r'[^a-zA-Z0-9\s]', '', header.lower())
        
        # Check for key words match
        target_words = set(target_clean.split())
        header_words = set(header_clean.split())
        
        # If at least 60% of words match
        if target_words and header_words:
            overlap = len(target_words.intersection(header_words))
            min_length = min(len(target_words), len(header_words))
            return overlap / min_length >= 0.6
        
        return False
    
    def format_period(self, period_value: Any, frequency: str) -> Optional[str]:
        """Format period value to standard format"""
        try:
            # Handle pandas Timestamp
            if hasattr(period_value, 'year') and hasattr(period_value, 'month'):
                year = period_value.year
                month = period_value.month
                
                if frequency == 'monthly':
                    return f"{year}-{month:02d}"
            
            # Handle Excel date serial numbers
            elif isinstance(period_value, (int, float)) and period_value > 30000:  # Excel date range
                try:
                    # Convert Excel serial date to datetime
                    excel_date = pd.to_datetime('1899-12-30') + pd.Timedelta(days=period_value)
                    year = excel_date.year
                    month = excel_date.month
                    
                    if frequency == 'monthly':
                        return f"{year}-{month:02d}"
                except:
                    pass
            
            # Handle string dates
            elif isinstance(period_value, str):
                if frequency == 'monthly' and re.match(r'^\d{4}-\d{2}$', period_value):
                    return period_value
                
                # Try to parse various date formats
                try:
                    parsed_date = pd.to_datetime(period_value)
                    year = parsed_date.year
                    month = parsed_date.month
                    
                    if frequency == 'monthly':
                        return f"{year}-{month:02d}"
                except:
                    pass
        
        except Exception as e:
            logger.debug(f"Error formatting period {period_value}: {e}")
        
        return None
    
    def combine_time_series(self, time_series_data: Dict[str, Dict], mapping: List[Dict], frequency: str) -> Dict[str, Any]:
        """Combine individual time series into unified dataset"""
        
        # Get all unique periods
        all_periods = set()
        for series in time_series_data.values():
            all_periods.update(series.keys())
        
        # Sort periods
        sorted_periods = sorted(list(all_periods))
        
        # Create headers following manual extraction format (no TIME_PERIOD header)
        headers = [m['code'] for m in mapping]
        descriptions = [f"CCRSI INDEX, {m['sheet']}, {m['column']}" for m in mapping]
        
        # Build data rows (period in first column, followed by data)
        data_rows = []
        for period in sorted_periods:
            row = [period]
            for mapping_item in mapping:
                code = mapping_item['code']
                value = time_series_data.get(code, {}).get(period)
                row.append(value)  # None for missing data (as per runbook)
            data_rows.append(row)
        
        return {
            "success": True,
            "headers": headers,
            "descriptions": descriptions,
            "data": data_rows,
            "metadata": {
                "frequency": frequency,
                "mapping_count": len(mapping),
                "period_count": len(data_rows),
                "latest_period": sorted_periods[-1] if sorted_periods else None,
                "earliest_period": sorted_periods[0] if sorted_periods else None,
                "series_with_data": len([k for k, v in time_series_data.items() if v])
            }
        }
    
    def export_to_excel(self, extracted_data: Dict[str, Any], output_prefix: str = "CCRSI_DATA") -> List[str]:
        """Export extracted data to Excel files matching AfricaAI format"""
        timestamp = datetime.now().strftime("%Y%m%d")
        exported_files = []
        
        # Export monthly data
        if extracted_data.get("monthly") and extracted_data["monthly"].get("success"):
            monthly_filename = f"{output_prefix}_M_{timestamp}.xlsx"
            self.export_single_dataset(extracted_data["monthly"], monthly_filename, "DATA")
            exported_files.append(monthly_filename)
            logger.info(f"📁 Monthly data exported: {monthly_filename}")
        
        return exported_files
    
    def export_single_dataset(self, dataset: Dict[str, Any], filename: str, sheet_name: str):
        """Export single dataset to Excel file in AfricaAI format"""
        try:
            # Prepare data in exact manual extraction format
            # Row 1: Empty cell in col 0, then COSTAR codes 
            # Row 2: Empty cell in col 0, then descriptions  
            # Row 3+: Time period in col 0, then data values
            
            # Add empty cell at start of headers and descriptions to match manual format
            headers_row = [None] + dataset["headers"]  # Empty cell + COSTAR codes
            descriptions_row = [None] + dataset["descriptions"]  # Empty cell + descriptions
            
            export_data = [
                headers_row,
                descriptions_row,
                *dataset["data"]  # Data already has time in first column
            ]
            
            # Create DataFrame
            df = pd.DataFrame(export_data)
            
            # Export to Excel with specific formatting
            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name=sheet_name, index=False, header=False, float_format='%.15f')
                
                # Get worksheet for formatting
                worksheet = writer.sheets[sheet_name]
                
                # Format header rows (freeze panes, bold headers)
                from openpyxl.styles import Font, PatternFill
                
                # Bold and highlight first two rows
                header_font = Font(bold=True)
                header_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
                
                for row in [1, 2]:  # First two rows
                    for col in range(1, len(dataset["headers"]) + 1):
                        cell = worksheet.cell(row=row, column=col)
                        cell.font = header_font
                        if row == 1:  # Code row gets gray background
                            cell.fill = header_fill
                
                # Apply number formatting with commas to data cells (starting from row 3)
                for row in range(3, worksheet.max_row + 1):
                    for col in range(2, worksheet.max_column + 1):  # Skip time period column (col 1)
                        cell = worksheet.cell(row=row, column=col)
                        if cell.value is not None and isinstance(cell.value, (int, float)):
                            # Format numbers with commas and appropriate decimal places
                            if abs(cell.value) >= 1000:
                                cell.number_format = '#,##0.00'
                            else:
                                cell.number_format = '0.00'
                
                # Freeze panes at row 3 (after headers)
                worksheet.freeze_panes = "A3"
                
                # Auto-adjust column widths
                for column in worksheet.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    
                    for cell in column:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    
                    adjusted_width = min(max_length + 2, 50)  # Cap at 50 characters
                    worksheet.column_dimensions[column_letter].width = adjusted_width
            
        except Exception as e:
            logger.error(f"❌ Error exporting {filename}: {e}")
            raise
    
    def validate_data(self, extracted_data: Dict[str, Any]) -> Dict[str, Any]:
        """Validate extracted data against expected patterns"""
        validation = {
            "monthly": {"valid": True, "issues": [], "stats": {}}
        }
        
        # Validate monthly data
        if extracted_data.get("monthly"):
            monthly_data = extracted_data["monthly"]
            validation["monthly"]["stats"] = monthly_data.get("metadata", {})
            
            if monthly_data.get("success"):
                # Check column count (19 metrics, no TIME_PERIOD header)
                expected_cols = 19
                actual_cols = len(monthly_data["headers"])
                if actual_cols != expected_cols:
                    validation["monthly"]["issues"].append(
                        f"Expected {expected_cols} columns, found {actual_cols}"
                    )
                    validation["monthly"]["valid"] = False
                
                # Check for 2025 data
                latest_period = monthly_data["metadata"]["latest_period"]
                if not latest_period or "2025" not in latest_period:
                    validation["monthly"]["issues"].append(
                        f"No 2025 data found. Latest: {latest_period}"
                    )
                    validation["monthly"]["valid"] = False
                
                # Check data completeness
                data_count = len(monthly_data["data"])
                if data_count < 300:  # Should have ~30 years of data
                    validation["monthly"]["issues"].append(
                        f"Low data count: {data_count} periods (expected 300+)"
                    )
            else:
                validation["monthly"]["valid"] = False
                validation["monthly"]["issues"].append("Monthly extraction failed")
        
        return validation


class CCRSIProcessor:
    """Main processor class with high-level interface"""
    
    def __init__(self):
        self.extractor = CCRSIDataExtractor()
    
    def process_file(self, file_path: str) -> Dict[str, Any]:
        """Process CCRSI Excel file and extract monthly data"""
        try:
            logger.info(f"\n{'='*60}")
            logger.info(f"PROCESSING: {Path(file_path).name}")
            logger.info(f"{'='*60}")
            
            # Extract data
            extraction_result = self.extractor.extract_data(file_path)
            
            if not extraction_result["success"]:
                return extraction_result
            
            extracted_data = extraction_result["data"]
            
            # Validate data
            validation = self.extractor.validate_data(extracted_data)
            
            # Print summary
            self.print_summary(extracted_data, validation)
            
            return {
                "success": True,
                "data": extracted_data,
                "validation": validation
            }
            
        except Exception as e:
            logger.error(f"❌ Processing failed: {e}")
            return {
                "success": False,
                "error": str(e)
            }
    
    def process_and_export(self, file_path: str, output_prefix: str = "CCRSI_MONTHLY") -> Dict[str, Any]:
        """Process file and export results"""
        # Process the file
        result = self.process_file(file_path)
        
        if not result["success"]:
            return result
        
        # Export data
        try:
            exported_files = self.extractor.export_to_excel(result["data"], output_prefix)
            
            logger.info(f"\n🎉 PROCESSING COMPLETED SUCCESSFULLY!")
            logger.info(f"📁 Output files created:")
            for file in exported_files:
                logger.info(f"   ✅ {file}")
            
            result["exported_files"] = exported_files
            return result
            
        except Exception as e:
            logger.error(f"❌ Export failed: {e}")
            result["export_error"] = str(e)
            return result
    
    def print_summary(self, extracted_data: Dict[str, Any], validation: Dict[str, Any]):
        """Print detailed processing summary"""
        logger.info('\n📊 EXTRACTION SUMMARY:')
        
        # Monthly summary
        if extracted_data.get("monthly"):
            monthly = extracted_data["monthly"]
            if monthly.get("success"):
                period_count = len(monthly["data"])
                latest = monthly["metadata"]["latest_period"]
                earliest = monthly["metadata"]["earliest_period"]
                series_count = monthly["metadata"]["series_with_data"]
                
                logger.info(f"📈 Monthly Data:")
                logger.info(f"   Periods: {period_count} ({earliest} to {latest})")
                logger.info(f"   Series with data: {series_count}/{len(self.extractor.monthly_mapping)}")
                
                if "processing_summary" in monthly:
                    summary = monthly["processing_summary"]
                    logger.info(f"   Processing: {summary['successful']} successful, {summary['failed']} failed")
            else:
                logger.warning("📈 Monthly Data: Extraction failed")
        
        # Validation summary
        logger.info('\n✅ VALIDATION RESULTS:')
        logger.info(f"Monthly valid: {validation['monthly']['valid']}")
        if validation["monthly"]["issues"]:
            for issue in validation["monthly"]["issues"]:
                logger.warning(f"   ⚠️  Monthly: {issue}")
    
    def analyze_file_structure(self, file_path: str) -> Dict[str, Any]:
        """Analyze file structure without extracting data"""
        logger.info(f"🔍 Analyzing file structure: {Path(file_path).name}")
        
        try:
            excel_file = pd.ExcelFile(file_path)
            analysis = self.extractor.analyze_all_sheets(excel_file)
            excel_file.close()
            
            # Print analysis results
            logger.info(f"\n📋 STRUCTURE ANALYSIS:")
            logger.info(f"Sheets found: {len(analysis)}")
            
            for sheet_name, info in analysis.items():
                if "error" not in info:
                    logger.info(f"\n📄 {sheet_name}:")
                    logger.info(f"   Shape: {info['shape']}")
                    logger.info(f"   Header row: {info['header_row']}")
                    logger.info(f"   Data start: {info['data_start_row']}")
                    logger.info(f"   Period columns: {len(info['period_columns'])}")
                    logger.info(f"   Data columns: {len(info['data_columns'])}")
                else:
                    logger.warning(f"⚠️  {sheet_name}: {info['error']}")
            
            return {"success": True, "analysis": analysis}
            
        except Exception as e:
            logger.error(f"❌ Analysis failed: {e}")
            return {"success": False, "error": str(e)}


def main():
    """Command line interface"""
    parser = argparse.ArgumentParser(description='CCRSI Monthly Data Extraction Tool')
    parser.add_argument('input_file', nargs='?', help='Path to CCRSI Excel file (optional - will auto-detect from downloads)')
    parser.add_argument('-o', '--output', help='Output file prefix', default='CCRSI_MONTHLY')
    parser.add_argument('-a', '--analyze-only', action='store_true', 
                       help='Only analyze file structure without extracting data')
    parser.add_argument('-v', '--verbose', action='store_true', help='Enable debug logging')
    
    args = parser.parse_args()
    
    # Auto-detect CCRSI file if not provided
    if not args.input_file:
        downloads_folder = Path.home() / "Downloads"
        ccrsi_files = list(downloads_folder.glob("*CCRSI*.xlsx"))
        if ccrsi_files:
            args.input_file = str(ccrsi_files[0])  # Use the first CCRSI file found
            logger.info(f"📂 Auto-detected CCRSI file: {args.input_file}")
        else:
            logger.error("❌ No CCRSI file found in Downloads folder. Please specify input file path.")
            return
    
    if args.verbose:
        logger.setLevel(logging.DEBUG)
    
    processor = CCRSIProcessor()
    
    try:
        if args.analyze_only:
            result = processor.analyze_file_structure(args.input_file)
        else:
            result = processor.process_and_export(args.input_file, args.output)
        
        if result["success"]:
            if not args.analyze_only and "validation" in result:
                validation = result["validation"]
                all_valid = validation["monthly"]["valid"]
                
                if all_valid:
                    logger.info("🎯 All validation checks passed!")
                else:
                    logger.warning("⚠️  Some validation issues found - please review output above")
            
            sys.exit(0)
        else:
            logger.error(f"❌ Operation failed: {result['error']}")
            sys.exit(1)
            
    except KeyboardInterrupt:
        logger.info("❌ Operation cancelled by user")
        sys.exit(1)
    except Exception as e:
        logger.error(f"💥 Unexpected error: {e}")
        if args.verbose:
            import traceback
            traceback.print_exc()
        sys.exit(1)


# Convenience functions for programmatic usage
def extract_monthly_data(file_path: str, output_prefix: str = "CCRSI_MONTHLY") -> Dict[str, Any]:
    """Extract only monthly data"""
    processor = CCRSIProcessor()
    return processor.process_and_export(file_path, output_prefix)


def validate_ccrsi_file(file_path: str) -> Dict[str, Any]:
    """Validate CCRSI file without exporting"""
    processor = CCRSIProcessor()
    return processor.process_file(file_path)


def analyze_ccrsi_structure(file_path: str) -> Dict[str, Any]:
    """Analyze CCRSI file structure"""
    processor = CCRSIProcessor()
    return processor.analyze_file_structure(file_path)


# Example usage for testing
def example_usage():
    """Example usage demonstrating all features"""
    
    # Example 1: Basic extraction
    logger.info("🧪 Example 1: Basic monthly extraction")
    result1 = extract_monthly_data("CCRSI Release  Jul2025.xlsx")
    
    # Example 2: File validation
    logger.info("🧪 Example 2: File validation")
    result2 = validate_ccrsi_file("CCRSI Release  Jul2025.xlsx")
    
    # Example 3: Structure analysis
    logger.info("🧪 Example 3: Structure analysis")
    result3 = analyze_ccrsi_structure("CCRSI Release  Jul2025.xlsx")
    
    return {
        "monthly_extraction": result1,
        "validation": result2,
        "structure_analysis": result3
    }


if __name__ == "__main__":
    main()
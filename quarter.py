#!/usr/bin/env python3
"""
CCRSI Quarterly Data Extraction Script (Simplified)
Extracts ONLY CoStar Commercial Repeat-Sale Indices QUARTERLY data from Excel files
Fixed column naming inconsistencies and simplified the extraction logic

Key Fixes:
- Corrected PropertyType column names (Value Weighted vs Value-Weighted)
- Simplified extraction logic focused only on quarterly data
- Enhanced error handling and logging
- Hard-coded positions for complex two-level header sheets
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

class CCRSIQuarterlyExtractor:
    """Simplified CCRSI quarterly data extractor with corrected mappings"""
    
    def __init__(self):
        self.setup_quarterly_mapping()
        self.setup_sheet_positions()
        
    def setup_quarterly_mapping(self):
        """Setup corrected quarterly mapping (44 metrics)"""
        self.quarterly_mapping = [
            {"code": "USA.COSTAR.RPT.MO.M", "sheet": "RegionalPropertyType", "column": "Midwest Office"},
            {"code": "USA.COSTAR.RPT.NR.M", "sheet": "RegionalPropertyType", "column": "Northeast Retail"},
            {"code": "USA.COSTAR.RPT.NI.M", "sheet": "RegionalPropertyType", "column": "Northeast Industrial"},
            {"code": "USA.COSTAR.RPT.SI.M", "sheet": "RegionalPropertyType", "column": "South Industrial"},
            {"code": "USA.COSTAR.RPT.SR.M", "sheet": "RegionalPropertyType", "column": "South Retail"},
            {"code": "USA.COSTAR.PM.USR.M", "sheet": "PrimeMarkets", "column": "U.S. Retail"},
            {"code": "USA.COSTAR.R.EWMC.M", "sheet": "Regional", "column": "Equal-Weighted_Midwest Composite"},
            {"code": "USA.COSTAR.R.VWWC.M", "sheet": "Regional", "column": "Value-Weighted_West Composite"},
            {"code": "USA.COSTAR.RPT.MI.M", "sheet": "RegionalPropertyType", "column": "Midwest Industrial"},
            {"code": "USA.COSTAR.R.EWNC.M", "sheet": "Regional", "column": "Equal-Weighted_Northeast Composite"},
            {"code": "USA.COSTAR.PT.VWUSI.M", "sheet": "PropertyType", "column": "Value Weighted_U.S. Industrial"},
            {"code": "USA.COSTAR.PT.VWUSM.M", "sheet": "PropertyType", "column": "Value Weighted_U.S. Multifamily"},
            {"code": "USA.COSTAR.RPT.MR.M", "sheet": "RegionalPropertyType", "column": "Midwest Retail"},
            {"code": "USA.COSTAR.RPT.WO.M", "sheet": "RegionalPropertyType", "column": "West Office"},
            {"code": "USA.COSTAR.RPT.WM.M", "sheet": "RegionalPropertyType", "column": "West Multifamily"},
            {"code": "USA.COSTAR.R.VWMC.M", "sheet": "Regional", "column": "Value-Weighted_Midwest Composite"},
            {"code": "USA.COSTAR.PT.VWUSO.M", "sheet": "PropertyType", "column": "Value Weighted_U.S. Office"},
            {"code": "USA.COSTAR.PT.VWUSR.M", "sheet": "PropertyType", "column": "Value Weighted_U.S. Retail"},
            {"code": "USA.COSTAR.RPT.NO.M", "sheet": "RegionalPropertyType", "column": "Northeast Office"},
            {"code": "USA.COSTAR.RPT.NM.M", "sheet": "RegionalPropertyType", "column": "Northeast Multifamily"},
            {"code": "USA.COSTAR.PM.POM.M", "sheet": "PrimeMarkets", "column": "Prime Office Metros"},
            {"code": "USA.COSTAR.PM.PRM.M", "sheet": "PrimeMarkets", "column": "Prime Retail Metros"},
            {"code": "USA.COSTAR.PM.PMM.M", "sheet": "PrimeMarkets", "column": "Prime Multifamily Metros"},
            {"code": "USA.COSTAR.R.EWSC.M", "sheet": "Regional", "column": "Equal-Weighted_South Composite"},
            {"code": "USA.COSTAR.PT.EWUSM.M", "sheet": "PropertyType", "column": "Equal-Weighted_U.S. Multifamily"},
            {"code": "USA.COSTAR.R.VWSC.M", "sheet": "Regional", "column": "Value-Weighted_South Composite"},
            {"code": "USA.COSTAR.PT.EWUSI.M", "sheet": "PropertyType", "column": "Equal-Weighted_U.S. Industrial"},
            {"code": "USA.COSTAR.RPT.MM.M", "sheet": "RegionalPropertyType", "column": "Midwest Multifamily"},
            {"code": "USA.COSTAR.RPT.WI.M", "sheet": "RegionalPropertyType", "column": "West Industrial"},
            {"code": "USA.COSTAR.PM.PIM.M", "sheet": "PrimeMarkets", "column": "Prime Industrial Metros"},
            {"code": "USA.COSTAR.PM.USI.M", "sheet": "PrimeMarkets", "column": "U.S. Industrial"},
            {"code": "USA.COSTAR.R.EWWC.M", "sheet": "Regional", "column": "Equal-Weighted_West Composite"},
            {"code": "USA.COSTAR.R.VWNC.M", "sheet": "Regional", "column": "Value-Weighted_Northeast Composite"},
            {"code": "USA.COSTAR.PT.EWUSO.M", "sheet": "PropertyType", "column": "Equal-Weighted_U.S. Office"},
            {"code": "USA.COSTAR.PT.EWUSH.M", "sheet": "PropertyType", "column": "Equal-Weighted_U.S. Hospitality"},
            {"code": "USA.COSTAR.PT.EWUSR.M", "sheet": "PropertyType", "column": "Equal-Weighted_U.S. Retail"},
            {"code": "USA.COSTAR.PT.EWUSL.M", "sheet": "PropertyType", "column": "Equal-Weighted_U.S. Land"},
            {"code": "USA.COSTAR.RPT.SO.M", "sheet": "RegionalPropertyType", "column": "South Office"},
            {"code": "USA.COSTAR.RPT.SM.M", "sheet": "RegionalPropertyType", "column": "South Multifamily"},
            {"code": "USA.COSTAR.RPT.WR.M", "sheet": "RegionalPropertyType", "column": "West Retail"},
            {"code": "USA.COSTAR.PM.USO.M", "sheet": "PrimeMarkets", "column": "U.S. Office"},
            {"code": "USA.COSTAR.PM.USM.M", "sheet": "PrimeMarkets", "column": "U.S. Multifamily"},
            {"code": "USA.COSTAR.NND.USCND.M", "sheet": "National-NonDistress", "column": "U.S. Composite Non-Distress"},
            {"code": "USA.COSTAR.NND.USIGND.M", "sheet": "National-NonDistress", "column": "U.S. Investment Grade Non-Distress"}
        ]
        
    def setup_sheet_positions(self):
        """Setup precise column positions for each sheet type"""
        
        # Hard-coded positions for two-level header sheets
        self.SHEET_POSITIONS = {
            "Regional": {
                "header_row": 5,
                "data_start_row": 6,
                "period_col": 13,  # Column N
                "has_two_level_headers": True,
                "columns": {
                    "Equal-Weighted_Midwest Composite": 14,     # Col O  
                    "Equal-Weighted_Northeast Composite": 15,   # Col P
                    "Equal-Weighted_South Composite": 16,       # Col Q
                    "Equal-Weighted_West Composite": 17,        # Col R
                    "Value-Weighted_Midwest Composite": 18,     # Col S
                    "Value-Weighted_Northeast Composite": 19,   # Col T
                    "Value-Weighted_South Composite": 20,       # Col U
                    "Value-Weighted_West Composite": 21,        # Col V
                }
            },
            "PropertyType": {
                "header_row": 5,
                "data_start_row": 6,
                "period_col": 15,  # Column P
                "has_two_level_headers": True,
                "columns": {
                    "Equal-Weighted_U.S. Office": 16,           # Col Q
                    "Equal-Weighted_U.S. Industrial": 17,       # Col R  
                    "Equal-Weighted_U.S. Retail": 18,           # Col S
                    "Equal-Weighted_U.S. Multifamily": 19,      # Col T
                    "Equal-Weighted_U.S. Land": 20,             # Col U
                    "Equal-Weighted_U.S. Hospitality": 21,      # Col V
                    "Value Weighted_U.S. Office": 22,           # Col W
                    "Value Weighted_U.S. Industrial": 23,       # Col X
                    "Value Weighted_U.S. Retail": 24,           # Col Y  
                    "Value Weighted_U.S. Multifamily": 25,      # Col Z
                }
            },
            "RegionalPropertyType": {
                "header_row": 4,
                "data_start_row": 5,
                "period_col": 13,  # Column N
                "has_two_level_headers": False,
                "columns": {}  # Will be detected dynamically
            },
            "PrimeMarkets": {
                "header_row": 4,
                "data_start_row": 5,
                "period_col": 13,  # Column N
                "has_two_level_headers": False,
                "columns": {}  # Will be detected dynamically
            },
            "National-NonDistress": {
                "header_row": 4,  # Row 5 (0-indexed)
                "data_start_row": 5,  # Row 6 (0-indexed)
                "period_col": 19,  # Column T (index 19) - use the second period column which aligns with the data
                "has_two_level_headers": False,
                "columns": {
                    # Hard-coded positions based on actual file structure
                    "U.S. Composite Non-Distress": 20,        # Column U (index 20)
                    "U.S. Investment Grade Non-Distress": 21  # Column V (index 21)
                }
            }
        }
        
    def extract_quarterly_data(self, file_path: str) -> Dict[str, Any]:
        """Main extraction method for quarterly data only"""
        logger.info(f"🚀 Starting CCRSI quarterly data extraction from {Path(file_path).name}")
        
        if not Path(file_path).exists():
            return {"success": False, "error": f"File not found: {file_path}"}
        
        try:
            excel_file = pd.ExcelFile(file_path)
            logger.info(f"📊 Found {len(excel_file.sheet_names)} sheets: {', '.join(excel_file.sheet_names)}")
            
            # Extract quarterly data
            time_series_data = {}
            processing_summary = {"successful": 0, "failed": 0, "warnings": []}
            
            for i, mapping_item in enumerate(self.quarterly_mapping, 1):
                sheet_name = mapping_item["sheet"]
                target_column = mapping_item["column"]
                code = mapping_item["code"]
                
                logger.debug(f"Processing {i}/{len(self.quarterly_mapping)}: {code}")
                
                try:
                    if sheet_name not in excel_file.sheet_names:
                        processing_summary["warnings"].append(f"Sheet '{sheet_name}' not found for {code}")
                        processing_summary["failed"] += 1
                        continue
                    
                    # Load sheet
                    df = pd.read_excel(excel_file, sheet_name=sheet_name, header=None)
                    
                    # Extract column data using appropriate method
                    column_data = self.extract_column_data(df, sheet_name, target_column, code)
                    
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
            
            excel_file.close()
            
            # Combine time series data
            result = self.combine_time_series(time_series_data)
            result["processing_summary"] = processing_summary
            
            logger.info(f"✅ Quarterly extraction: {processing_summary['successful']} successful, {processing_summary['failed']} failed")
            
            return {"success": True, "data": result}
            
        except Exception as e:
            logger.error(f"❌ Extraction failed: {e}")
            return {"success": False, "error": str(e)}
    
    def extract_column_data(self, df: pd.DataFrame, sheet_name: str, target_column: str, code: str) -> Dict[str, Union[float, int]]:
        """Extract data from specific column using appropriate method"""
        
        if sheet_name not in self.SHEET_POSITIONS:
            logger.warning(f"Unknown sheet: {sheet_name}")
            return {}
        
        sheet_config = self.SHEET_POSITIONS[sheet_name]
        
        # Use hard-coded positions for two-level header sheets AND National-NonDistress
        if sheet_config.get("has_two_level_headers", False) or sheet_name == "National-NonDistress":
            return self.extract_with_hard_coded_positions(df, sheet_name, target_column, code)
        else:
            return self.extract_with_dynamic_detection(df, sheet_name, target_column, code)
    
    def extract_with_hard_coded_positions(self, df: pd.DataFrame, sheet_name: str, target_column: str, code: str) -> Dict[str, Union[float, int]]:
        """Extract data using precise hard-coded column positions"""
        try:
            sheet_config = self.SHEET_POSITIONS[sheet_name]
            period_col = sheet_config["period_col"]
            data_start_row = sheet_config["data_start_row"]
            
            # Find target column position
            target_col = sheet_config["columns"].get(target_column)
            
            if target_col is None:
                logger.warning(f"❌ [{code}] Hard-coded position not found for '{target_column}' in '{sheet_name}'")
                logger.debug(f"Available columns: {list(sheet_config['columns'].keys())}")
                return {}
            
            logger.debug(f"[{code}] Using positions - Period: col {period_col}, Data: col {target_col}")
            
            return self.extract_data_from_positions(df, period_col, target_col, data_start_row, target_column)
            
        except Exception as e:
            logger.error(f"❌ Hard-coded extraction failed for {code}: {e}")
            return {}
    
    def extract_with_dynamic_detection(self, df: pd.DataFrame, sheet_name: str, target_column: str, code: str) -> Dict[str, Union[float, int]]:
        """Extract data using dynamic column detection for simple sheets"""
        try:
            sheet_config = self.SHEET_POSITIONS[sheet_name]
            header_row = sheet_config["header_row"]
            period_col = sheet_config["period_col"]
            data_start_row = sheet_config["data_start_row"]
            
            # Find target column by scanning headers
            if header_row >= len(df):
                logger.warning(f"❌ [{code}] Header row {header_row} not found in {sheet_name}")
                return {}
            
            header_data = df.iloc[header_row]
            target_col = -1
            
            # Look for exact match first
            for col_idx, cell_value in enumerate(header_data):
                if pd.notna(cell_value) and str(cell_value).strip() == target_column:
                    target_col = col_idx
                    break
            
            # If no exact match, try fuzzy matching
            if target_col == -1:
                for col_idx, cell_value in enumerate(header_data):
                    if pd.notna(cell_value):
                        cell_str = str(cell_value).strip()
                        if target_column.lower() in cell_str.lower() or cell_str.lower() in target_column.lower():
                            target_col = col_idx
                            logger.debug(f"[{code}] Fuzzy match: '{target_column}' -> '{cell_str}'")
                            break
            
            if target_col == -1:
                logger.warning(f"❌ [{code}] Column '{target_column}' not found in {sheet_name}")
                return {}
            
            logger.debug(f"[{code}] Dynamic positions - Period: col {period_col}, Data: col {target_col}")
            
            return self.extract_data_from_positions(df, period_col, target_col, data_start_row, target_column)
            
        except Exception as e:
            logger.error(f"❌ Dynamic extraction failed for {code}: {e}")
            return {}
    
    def extract_data_from_positions(self, df: pd.DataFrame, period_col: int, data_col: int, start_row: int, column_name: str = "") -> Dict[str, Union[float, int]]:
        """Core data extraction from specified positions"""
        column_data = {}
        
        try:
            for row_idx in range(start_row, len(df)):
                try:
                    # Check if columns exist
                    if df.shape[1] <= max(period_col, data_col):
                        continue
                    
                    period_value = df.iloc[row_idx, period_col]
                    data_value = df.iloc[row_idx, data_col]
                    
                    # Skip empty or invalid periods
                    if pd.isna(period_value) or not str(period_value).strip():
                        continue
                    
                    # Skip empty data values
                    if pd.isna(data_value):
                        continue
                    
                    # Format period to quarterly format
                    formatted_period = self.format_quarterly_period(period_value)
                    if not formatted_period:
                        continue
                    
                    # Convert data value to numeric
                    numeric_value = self.convert_to_numeric(data_value)
                    if numeric_value is not None:
                        # Apply percentage conversion if needed
                        if '%' in column_name:
                            numeric_value *= 100
                        column_data[formatted_period] = numeric_value
                
                except (IndexError, KeyError):
                    continue  # Skip problematic rows
        
        except Exception as e:
            logger.debug(f"Error in data extraction: {e}")
        
        return column_data
    
    def convert_to_numeric(self, value: Any) -> Optional[float]:
        """Convert value to numeric, handling various formats"""
        try:
            if isinstance(value, (int, float)):
                return float(value)
            elif isinstance(value, str):
                # Remove commas and convert
                cleaned = value.replace(',', '').strip()
                if cleaned:
                    return float(cleaned)
            return None
        except (ValueError, TypeError):
            return None
    
    def format_quarterly_period(self, period_value: Any) -> Optional[str]:
        """Format period value to quarterly format (YYYY-Q#)"""
        try:
            # Handle pandas Timestamp
            if hasattr(period_value, 'year') and hasattr(period_value, 'month'):
                year = period_value.year
                month = period_value.month
                quarter = (month - 1) // 3 + 1
                return f"{year}-Q{quarter}"
            
            # Handle Excel date serial numbers
            elif isinstance(period_value, (int, float)) and period_value > 30000:
                try:
                    # Convert Excel serial date to datetime
                    excel_date = pd.to_datetime('1899-12-30') + pd.Timedelta(days=period_value)
                    year = excel_date.year
                    month = excel_date.month
                    quarter = (month - 1) // 3 + 1
                    return f"{year}-Q{quarter}"
                except:
                    pass
            
            # Handle string dates
            elif isinstance(period_value, str):
                period_str = period_value.strip()
                
                # Already in quarterly format
                if re.match(r'^\d{4}-Q[1-4]', period_str):
                    return period_str
                
                # Try to parse as date
                try:
                    parsed_date = pd.to_datetime(period_str)
                    year = parsed_date.year
                    month = parsed_date.month
                    quarter = (month - 1) // 3 + 1
                    return f"{year}-Q{quarter}"
                except:
                    pass
        
        except Exception as e:
            logger.debug(f"Error formatting period {period_value}: {e}")
        
        return None
    
    def combine_time_series(self, time_series_data: Dict[str, Dict]) -> Dict[str, Any]:
        """Combine individual time series into unified quarterly dataset"""
        
        # Get all unique periods and sort them
        all_periods = set()
        for series in time_series_data.values():
            all_periods.update(series.keys())
        
        sorted_periods = sorted(list(all_periods))
        
        # Create headers and descriptions
        headers = [m['code'] for m in self.quarterly_mapping]
        descriptions = [f"CCRSI INDEX, {m['sheet']}, {m['column']}" for m in self.quarterly_mapping]
        
        # Build data rows (period in first column, followed by data)
        data_rows = []
        for period in sorted_periods:
            row = [period]
            for mapping_item in self.quarterly_mapping:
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
                "frequency": "quarterly",
                "mapping_count": len(self.quarterly_mapping),
                "period_count": len(data_rows),
                "latest_period": sorted_periods[-1] if sorted_periods else None,
                "earliest_period": sorted_periods[0] if sorted_periods else None,
                "series_with_data": len([k for k, v in time_series_data.items() if v])
            }
        }
    
    def export_to_excel(self, quarterly_data: Dict[str, Any], output_prefix: str = "CCRSI_QUARTERLY") -> str:
        """Export quarterly data to Excel file in AfricaAI format"""
        timestamp = datetime.now().strftime("%Y%m%d")
        filename = f"{output_prefix}_Q_{timestamp}.xlsx"
        
        try:
            # Prepare data in AfricaAI format
            # Row 1: Empty cell in col 0, then COSTAR codes 
            # Row 2: Empty cell in col 0, then descriptions  
            # Row 3+: Time period in col 0, then data values
            
            headers_row = [None] + quarterly_data["headers"]  # Empty cell + codes
            descriptions_row = [None] + quarterly_data["descriptions"]  # Empty cell + descriptions
            
            export_data = [
                headers_row,
                descriptions_row,
                *quarterly_data["data"]  # Data already has time in first column
            ]
            
            # Create DataFrame
            df = pd.DataFrame(export_data)
            
            # Export to Excel with formatting
            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name='Data', index=False, header=False, float_format='%.15f')
                
                # Get worksheet for formatting
                worksheet = writer.sheets['Data']
                
                # Format header rows
                try:
                    from openpyxl.styles import Font, PatternFill
                    
                    # Bold and highlight first two rows
                    header_font = Font(bold=True)
                    header_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
                    
                    for row in [1, 2]:  # First two rows
                        for col in range(1, len(quarterly_data["headers"]) + 2):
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
                    
                except ImportError:
                    logger.warning("openpyxl styling not available - exported without formatting")
            
            logger.info(f"📁 Quarterly data exported: {filename}")
            return filename
            
        except Exception as e:
            logger.error(f"❌ Error exporting {filename}: {e}")
            raise
    
    def validate_data(self, quarterly_data: Dict[str, Any]) -> Dict[str, Any]:
        """Validate extracted quarterly data"""
        validation = {
            "valid": True,
            "issues": [],
            "stats": {}
        }
        
        if quarterly_data.get("success"):
            metadata = quarterly_data.get("metadata", {})
            validation["stats"] = metadata
            
            # Check column count (44 metrics expected)
            expected_cols = 44
            actual_cols = len(quarterly_data["headers"])
            if actual_cols != expected_cols:
                validation["issues"].append(
                    f"Expected {expected_cols} columns, found {actual_cols}"
                )
                validation["valid"] = False
            
            # Check for recent data
            latest_period = metadata.get("latest_period")
            if not latest_period or "2024" not in latest_period and "2025" not in latest_period:
                validation["issues"].append(
                    f"No recent data found. Latest: {latest_period}"
                )
                validation["valid"] = False
            
            # Check data completeness
            data_count = len(quarterly_data["data"])
            if data_count < 100:  # Should have ~30 years * 4 quarters
                validation["issues"].append(
                    f"Low data count: {data_count} periods (expected 100+)"
                )
            
            # Check series with data
            series_with_data = metadata.get("series_with_data", 0)
            if series_with_data < 40:  # Should have most of the 44 series
                validation["issues"].append(
                    f"Low series count: {series_with_data}/44 series have data"
                )
        else:
            validation["valid"] = False
            validation["issues"].append("Quarterly extraction failed")
        
        return validation


class CCRSIQuarterlyProcessor:
    """Main processor for quarterly-only extraction"""
    
    def __init__(self):
        self.extractor = CCRSIQuarterlyExtractor()
    
    def process_file(self, file_path: str) -> Dict[str, Any]:
        """Process CCRSI Excel file and extract quarterly data only"""
        try:
            logger.info(f"\n{'='*60}")
            logger.info(f"PROCESSING QUARTERLY DATA: {Path(file_path).name}")
            logger.info(f"{'='*60}")
            
            # Extract quarterly data
            extraction_result = self.extractor.extract_quarterly_data(file_path)
            
            if not extraction_result["success"]:
                return extraction_result
            
            quarterly_data = extraction_result["data"]
            
            # Validate data
            validation = self.extractor.validate_data(quarterly_data)
            
            # Print summary
            self.print_summary(quarterly_data, validation)
            
            return {
                "success": True,
                "quarterly": quarterly_data,
                "validation": validation
            }
            
        except Exception as e:
            logger.error(f"❌ Processing failed: {e}")
            return {
                "success": False,
                "error": str(e)
            }
    
    def process_and_export(self, file_path: str, output_prefix: str = "CCRSI_QUARTERLY") -> Dict[str, Any]:
        """Process file and export quarterly results"""
        # Process the file
        result = self.process_file(file_path)
        
        if not result["success"]:
            return result
        
        # Export data
        try:
            filename = self.extractor.export_to_excel(result["quarterly"], output_prefix)
            
            logger.info(f"\n🎉 QUARTERLY PROCESSING COMPLETED SUCCESSFULLY!")
            logger.info(f"📁 Output file created: {filename}")
            
            result["exported_file"] = filename
            return result
            
        except Exception as e:
            logger.error(f"❌ Export failed: {e}")
            result["export_error"] = str(e)
            return result
    
    def print_summary(self, quarterly_data: Dict[str, Any], validation: Dict[str, Any]):
        """Print detailed processing summary"""
        logger.info('\n📊 QUARTERLY EXTRACTION SUMMARY:')
        
        if quarterly_data.get("success"):
            metadata = quarterly_data.get("metadata", {})
            processing = quarterly_data.get("processing_summary", {})
            
            logger.info(f"📈 Quarterly Data:")
            logger.info(f"   Periods: {metadata.get('period_count', 0)} ({metadata.get('earliest_period')} to {metadata.get('latest_period')})")
            logger.info(f"   Series with data: {metadata.get('series_with_data', 0)}/44")
            logger.info(f"   Processing: {processing.get('successful', 0)} successful, {processing.get('failed', 0)} failed")
            
            # Show sample of warnings
            if processing.get("warnings"):
                logger.info(f"   Sample warnings:")
                for warning in processing["warnings"][:3]:
                    logger.warning(f"     ⚠️  {warning}")
        else:
            logger.warning("📈 Quarterly Data: Extraction failed")
        
        # Validation summary
        logger.info('\n✅ VALIDATION RESULTS:')
        logger.info(f"Valid: {validation['valid']}")
        if validation["issues"]:
            for issue in validation["issues"]:
                logger.warning(f"   ⚠️  {issue}")
    
    def debug_column_matching(self, file_path: str, sheet_name: str) -> Dict[str, Any]:
        """Debug column matching for a specific sheet"""
        logger.info(f"🔍 Debugging column matching for sheet: {sheet_name}")
        
        try:
            excel_file = pd.ExcelFile(file_path)
            if sheet_name not in excel_file.sheet_names:
                return {"error": f"Sheet {sheet_name} not found"}
            
            df = pd.read_excel(excel_file, sheet_name=sheet_name, header=None)
            sheet_config = self.extractor.SHEET_POSITIONS.get(sheet_name, {})
            
            debug_info = {
                "sheet_name": sheet_name,
                "sheet_shape": df.shape,
                "config": sheet_config,
                "available_columns": {},
                "expected_columns": []
            }
            
            # Get expected columns for this sheet
            for mapping in self.extractor.quarterly_mapping:
                if mapping["sheet"] == sheet_name:
                    debug_info["expected_columns"].append(mapping["column"])
            
            # Analyze available columns
            if sheet_config.get("has_two_level_headers"):
                # Show hard-coded positions
                debug_info["available_columns"] = sheet_config.get("columns", {})
                debug_info["method"] = "hard_coded_positions"
            else:
                # Show detected headers
                header_row = sheet_config.get("header_row", 4)
                if header_row < len(df):
                    header_data = df.iloc[header_row]
                    for col_idx, cell_value in enumerate(header_data):
                        if pd.notna(cell_value):
                            debug_info["available_columns"][str(cell_value).strip()] = col_idx
                debug_info["method"] = "dynamic_detection"
            
            excel_file.close()
            
            # Print debug info
            logger.info(f"Sheet: {sheet_name}")
            logger.info(f"Method: {debug_info['method']}")
            logger.info(f"Available columns: {list(debug_info['available_columns'].keys())}")
            logger.info(f"Expected columns: {debug_info['expected_columns']}")
            
            # Check matches
            logger.info("Column matching:")
            for expected in debug_info['expected_columns']:
                if expected in debug_info['available_columns']:
                    logger.info(f"  ✅ {expected}")
                else:
                    logger.warning(f"  ❌ {expected} (NOT FOUND)")
            
            return debug_info
            
        except Exception as e:
            logger.error(f"Debug failed: {e}")
            return {"error": str(e)}


def main():
    """Command line interface for quarterly-only extraction"""
    parser = argparse.ArgumentParser(description='CCRSI Quarterly Data Extraction Tool')
    parser.add_argument('input_file', nargs='?', help='Path to CCRSI Excel file')
    parser.add_argument('-o', '--output', help='Output file prefix', default='CCRSI_QUARTERLY')
    parser.add_argument('-v', '--verbose', action='store_true', help='Enable debug logging')
    parser.add_argument('--debug-sheet', help='Debug column matching for specific sheet')
    
    args = parser.parse_args()
    
    if args.verbose:
        logger.setLevel(logging.DEBUG)
    
    # Auto-detect CCRSI file if not provided
    if not args.input_file:
        downloads_folder = Path.home() / "Downloads"
        logger.info(f"📂 Searching for CCRSI file in {downloads_folder}...")
        
        # Look for source files (with "Release" in name)
        source_files = list(downloads_folder.glob("*CCRSI*Release*.xlsx"))
        
        if not source_files:
            # Fallback to any CCRSI file that's not our output
            all_files = list(downloads_folder.glob("*CCRSI*.xlsx"))
            source_files = [f for f in all_files if not f.name.startswith(('CCRSI_QUARTERLY', 'CCRSI_DATA', 'CCRSI_EXTRACTED'))]
        
        if source_files:
            source_files.sort(key=lambda f: f.stat().st_mtime, reverse=True)
            args.input_file = str(source_files[0])
            logger.info(f"✅ Auto-detected: {args.input_file}")
        else:
            logger.error("❌ No CCRSI source file found in Downloads folder.")
            print("\nUsage: python quarterly_extractor.py [path_to_ccrsi_file.xlsx]")
            return
    
    processor = CCRSIQuarterlyProcessor()
    
    try:
        if args.debug_sheet:
            # Debug mode for specific sheet
            processor.debug_column_matching(args.input_file, args.debug_sheet)
        else:
            # Normal processing
            result = processor.process_and_export(args.input_file, args.output)
            
            if result["success"]:
                validation = result["validation"]
                if validation["valid"]:
                    logger.info("🎯 All validation checks passed!")
                else:
                    logger.warning("⚠️  Some validation issues found - please review output above")
                sys.exit(0)
            else:
                logger.error(f"❌ Processing failed: {result.get('error', 'Unknown error')}")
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
def extract_quarterly_only(file_path: str, output_prefix: str = "CCRSI_QUARTERLY") -> Dict[str, Any]:
    """Extract only quarterly CCRSI data"""
    processor = CCRSIQuarterlyProcessor()
    return processor.process_and_export(file_path, output_prefix)


def validate_quarterly_extraction(file_path: str) -> Dict[str, Any]:
    """Validate quarterly extraction without exporting"""
    processor = CCRSIQuarterlyProcessor()
    return processor.process_file(file_path)


def debug_sheet_columns(file_path: str, sheet_name: str) -> Dict[str, Any]:
    """Debug column matching for a specific sheet"""
    processor = CCRSIQuarterlyProcessor()
    return processor.debug_column_matching(file_path, sheet_name)


if __name__ == "__main__":
    main()
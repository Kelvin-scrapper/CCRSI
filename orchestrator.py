#!/usr/bin/env python3
"""
CCRSI Pipeline Orchestrator
Coordinates the execution of the complete CCRSI data pipeline:
1. Downloads CCRSI Excel file from CoStar website
2. Extracts monthly data from the downloaded file
3. Extracts quarterly data from the downloaded file

This orchestrator manages the entire pipeline and handles errors gracefully.
"""

import logging
import sys
from pathlib import Path
from typing import Dict, Any, Optional, List
from datetime import datetime
import traceback
import time
import argparse

# Import the individual pipeline components
try:
    from main import CoStarCCRSIScraper
    from map_monthly import CCRSIProcessor as MonthlyProcessor
    from quarter import CCRSIQuarterlyProcessor as QuarterlyProcessor
except ImportError as e:
    print(f"❌ Error importing pipeline components: {e}")
    print("Make sure all required files (main.py, map_monthly.py, quarter.py) are in the same directory.")
    sys.exit(1)

# Setup logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler(f'ccrsi_pipeline_{datetime.now().strftime("%Y%m%d_%H%M%S")}.log')
    ]
)
logger = logging.getLogger(__name__)


class CCRSIPipelineOrchestrator:
    """Main orchestrator for the complete CCRSI data pipeline"""
    
    def __init__(self, output_folder: Optional[str] = None):
        """
        Initialize the orchestrator
        
        Args:
            output_folder: Optional custom output folder (defaults to ./output)
        """
        self.output_folder = Path(output_folder) if output_folder else Path("./output")
        self.output_folder.mkdir(exist_ok=True)
        
        self.scraper = CoStarCCRSIScraper()
        self.monthly_processor = MonthlyProcessor()
        self.quarterly_processor = QuarterlyProcessor()
        
        self.pipeline_results = {
            "download": {"success": False, "file_path": None, "error": None},
            "monthly": {"success": False, "output_files": [], "error": None},
            "quarterly": {"success": False, "output_files": [], "error": None}
        }
        
        logger.info(f"🚀 CCRSI Pipeline Orchestrator initialized")
        logger.info(f"📁 Output folder: {self.output_folder.absolute()}")
    
    def run_full_pipeline(self, skip_download: bool = False, excel_file_path: Optional[str] = None) -> Dict[str, Any]:
        """
        Run the complete CCRSI pipeline
        
        Args:
            skip_download: If True, skip download step and use existing file
            excel_file_path: Path to existing Excel file (used when skip_download=True)
        
        Returns:
            Dictionary with pipeline results and status
        """
        logger.info("=" * 80)
        logger.info("🎯 STARTING COMPLETE CCRSI DATA PIPELINE")
        logger.info("=" * 80)
        
        pipeline_start_time = time.time()
        
        try:
            # Step 1: Download CCRSI Excel file (or use existing)
            if skip_download and excel_file_path:
                logger.info("⏭️  Skipping download step - using provided file")
                if Path(excel_file_path).exists():
                    self.pipeline_results["download"]["success"] = True
                    self.pipeline_results["download"]["file_path"] = excel_file_path
                else:
                    raise FileNotFoundError(f"Provided Excel file not found: {excel_file_path}")
            else:
                excel_file_path = self._run_download_step()
                if not excel_file_path:
                    return self._create_final_result("Download failed", pipeline_start_time)
            
            # Step 2: Extract monthly data
            self._run_monthly_extraction_step(excel_file_path)
            
            # Step 3: Extract quarterly data
            self._run_quarterly_extraction_step(excel_file_path)
            
            # Generate final report
            return self._create_final_result("Pipeline completed successfully", pipeline_start_time)
            
        except Exception as e:
            logger.error(f"💥 Pipeline failed with unexpected error: {e}")
            if logger.isEnabledFor(logging.DEBUG):
                logger.debug(traceback.format_exc())
            return self._create_final_result(f"Pipeline failed: {str(e)}", pipeline_start_time)
    
    def _run_download_step(self) -> Optional[str]:
        """Run the download step and return path to downloaded file"""
        logger.info("\n" + "=" * 60)
        logger.info("📥 STEP 1: DOWNLOADING CCRSI EXCEL FILE")
        logger.info("=" * 60)
        
        try:
            downloaded_file = self.scraper.run()
            
            if downloaded_file and Path(downloaded_file).exists():
                self.pipeline_results["download"]["success"] = True
                self.pipeline_results["download"]["file_path"] = downloaded_file
                logger.info(f"✅ Download successful: {downloaded_file}")
                return downloaded_file
            else:
                error_msg = "Download failed - no file returned"
                self.pipeline_results["download"]["error"] = error_msg
                logger.error(f"❌ {error_msg}")
                return None
                
        except Exception as e:
            error_msg = f"Download step failed: {str(e)}"
            self.pipeline_results["download"]["error"] = error_msg
            logger.error(f"❌ {error_msg}")
            if logger.isEnabledFor(logging.DEBUG):
                logger.debug(traceback.format_exc())
            return None
    
    def _run_monthly_extraction_step(self, excel_file_path: str):
        """Run the monthly data extraction step"""
        logger.info("\n" + "=" * 60)
        logger.info("📊 STEP 2: EXTRACTING MONTHLY DATA")
        logger.info("=" * 60)
        
        try:
            # Create output file prefix with timestamp
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_prefix = str(self.output_folder / f"CCRSI_MONTHLY_{timestamp}")
            
            # Process monthly data
            result = self.monthly_processor.process_and_export(excel_file_path, output_prefix)
            
            if result.get("success"):
                self.pipeline_results["monthly"]["success"] = True
                if "exported_files" in result:
                    self.pipeline_results["monthly"]["output_files"] = result["exported_files"]
                logger.info("✅ Monthly extraction completed successfully")
                
                # Log validation results
                if "validation" in result:
                    validation = result["validation"]
                    if validation.get("monthly", {}).get("valid"):
                        logger.info("✅ Monthly data validation passed")
                    else:
                        issues = validation.get("monthly", {}).get("issues", [])
                        logger.warning(f"⚠️  Monthly validation issues: {issues}")
            else:
                error_msg = result.get("error", "Unknown error in monthly extraction")
                self.pipeline_results["monthly"]["error"] = error_msg
                logger.error(f"❌ Monthly extraction failed: {error_msg}")
                
        except Exception as e:
            error_msg = f"Monthly extraction step failed: {str(e)}"
            self.pipeline_results["monthly"]["error"] = error_msg
            logger.error(f"❌ {error_msg}")
            if logger.isEnabledFor(logging.DEBUG):
                logger.debug(traceback.format_exc())
    
    def _run_quarterly_extraction_step(self, excel_file_path: str):
        """Run the quarterly data extraction step"""
        logger.info("\n" + "=" * 60)
        logger.info("📊 STEP 3: EXTRACTING QUARTERLY DATA")
        logger.info("=" * 60)
        
        try:
            # Create output file prefix with timestamp
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            output_prefix = str(self.output_folder / f"CCRSI_QUARTERLY_{timestamp}")
            
            # Process quarterly data
            result = self.quarterly_processor.process_and_export(excel_file_path, output_prefix)
            
            if result.get("success"):
                self.pipeline_results["quarterly"]["success"] = True
                if "exported_file" in result:
                    self.pipeline_results["quarterly"]["output_files"] = [result["exported_file"]]
                logger.info("✅ Quarterly extraction completed successfully")
                
                # Log validation results
                if "validation" in result:
                    validation = result["validation"]
                    if validation.get("valid"):
                        logger.info("✅ Quarterly data validation passed")
                    else:
                        issues = validation.get("issues", [])
                        logger.warning(f"⚠️  Quarterly validation issues: {issues}")
            else:
                error_msg = result.get("error", "Unknown error in quarterly extraction")
                self.pipeline_results["quarterly"]["error"] = error_msg
                logger.error(f"❌ Quarterly extraction failed: {error_msg}")
                
        except Exception as e:
            error_msg = f"Quarterly extraction step failed: {str(e)}"
            self.pipeline_results["quarterly"]["error"] = error_msg
            logger.error(f"❌ {error_msg}")
            if logger.isEnabledFor(logging.DEBUG):
                logger.debug(traceback.format_exc())
    
    def _create_final_result(self, status_message: str, start_time: float) -> Dict[str, Any]:
        """Create the final pipeline result summary"""
        end_time = time.time()
        duration = end_time - start_time
        
        # Count successful steps
        successful_steps = sum([
            self.pipeline_results["download"]["success"],
            self.pipeline_results["monthly"]["success"],
            self.pipeline_results["quarterly"]["success"]
        ])
        
        # Collect all output files
        all_output_files = []
        all_output_files.extend(self.pipeline_results["monthly"]["output_files"])
        all_output_files.extend(self.pipeline_results["quarterly"]["output_files"])
        
        final_result = {
            "pipeline_success": successful_steps >= 2,  # At least download + one extraction
            "status_message": status_message,
            "duration_seconds": round(duration, 2),
            "steps_completed": successful_steps,
            "total_steps": 3,
            "results": self.pipeline_results.copy(),
            "output_files": all_output_files,
            "timestamp": datetime.now().isoformat()
        }
        
        # Log final summary
        self._log_final_summary(final_result)
        
        return final_result
    
    def _log_final_summary(self, final_result: Dict[str, Any]):
        """Log the final pipeline summary"""
        logger.info("\n" + "=" * 80)
        logger.info("🎯 PIPELINE EXECUTION SUMMARY")
        logger.info("=" * 80)
        
        # Overall status
        if final_result["pipeline_success"]:
            logger.info(f"✅ PIPELINE SUCCESS: {final_result['status_message']}")
        else:
            logger.error(f"❌ PIPELINE FAILED: {final_result['status_message']}")
        
        # Execution details
        logger.info(f"⏱️  Total execution time: {final_result['duration_seconds']} seconds")
        logger.info(f"📊 Steps completed: {final_result['steps_completed']}/{final_result['total_steps']}")
        
        # Step-by-step results
        logger.info("\n📋 STEP RESULTS:")
        
        # Download step
        download = final_result["results"]["download"]
        if download["success"]:
            logger.info(f"  ✅ Download: {download['file_path']}")
        else:
            logger.error(f"  ❌ Download: {download['error']}")
        
        # Monthly step
        monthly = final_result["results"]["monthly"]
        if monthly["success"]:
            file_count = len(monthly["output_files"])
            logger.info(f"  ✅ Monthly: {file_count} file(s) created")
        else:
            logger.error(f"  ❌ Monthly: {monthly['error']}")
        
        # Quarterly step
        quarterly = final_result["results"]["quarterly"]
        if quarterly["success"]:
            file_count = len(quarterly["output_files"])
            logger.info(f"  ✅ Quarterly: {file_count} file(s) created")
        else:
            logger.error(f"  ❌ Quarterly: {quarterly['error']}")
        
        # Output files
        if final_result["output_files"]:
            logger.info("\n📁 OUTPUT FILES CREATED:")
            for file_path in final_result["output_files"]:
                if Path(file_path).exists():
                    file_size = Path(file_path).stat().st_size
                    logger.info(f"  📄 {file_path} ({file_size:,} bytes)")
                else:
                    logger.warning(f"  ⚠️  {file_path} (file not found)")
        else:
            logger.warning("📁 No output files were created")
        
        logger.info("=" * 80)
    
    def run_individual_step(self, step: str, excel_file_path: Optional[str] = None) -> Dict[str, Any]:
        """
        Run an individual pipeline step
        
        Args:
            step: One of 'download', 'monthly', 'quarterly'
            excel_file_path: Path to Excel file (required for monthly/quarterly)
        
        Returns:
            Dictionary with step results
        """
        start_time = time.time()
        
        if step == "download":
            logger.info("🎯 Running download step only")
            file_path = self._run_download_step()
            return self._create_final_result("Download step completed", start_time)
            
        elif step == "monthly":
            if not excel_file_path or not Path(excel_file_path).exists():
                return {"success": False, "error": "Valid Excel file path required for monthly extraction"}
            
            logger.info("🎯 Running monthly extraction step only")
            self._run_monthly_extraction_step(excel_file_path)
            return self._create_final_result("Monthly extraction completed", start_time)
            
        elif step == "quarterly":
            if not excel_file_path or not Path(excel_file_path).exists():
                return {"success": False, "error": "Valid Excel file path required for quarterly extraction"}
            
            logger.info("🎯 Running quarterly extraction step only")
            self._run_quarterly_extraction_step(excel_file_path)
            return self._create_final_result("Quarterly extraction completed", start_time)
            
        else:
            return {"success": False, "error": f"Unknown step: {step}. Use 'download', 'monthly', or 'quarterly'"}


def main():
    """Command line interface for the pipeline orchestrator"""
    parser = argparse.ArgumentParser(
        description='CCRSI Data Pipeline Orchestrator',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python orchestrator.py                           # Run full pipeline
  python orchestrator.py --skip-download file.xlsx  # Skip download, use existing file
  python orchestrator.py --step monthly file.xlsx    # Run only monthly extraction
  python orchestrator.py --step quarterly file.xlsx  # Run only quarterly extraction
  python orchestrator.py --step download             # Run only download
        """
    )
    
    parser.add_argument(
        'excel_file', 
        nargs='?', 
        help='Path to existing CCRSI Excel file (required for --skip-download or individual steps)'
    )
    
    parser.add_argument(
        '--skip-download', 
        action='store_true',
        help='Skip download step and use provided Excel file'
    )
    
    parser.add_argument(
        '--step', 
        choices=['download', 'monthly', 'quarterly'],
        help='Run only a specific pipeline step'
    )
    
    parser.add_argument(
        '-o', '--output-folder',
        help='Custom output folder for generated files',
        default='./output'
    )
    
    parser.add_argument(
        '-v', '--verbose',
        action='store_true',
        help='Enable verbose debug logging'
    )
    
    args = parser.parse_args()
    
    # Set logging level
    if args.verbose:
        logging.getLogger().setLevel(logging.DEBUG)
        logger.debug("Debug logging enabled")
    
    # Validate arguments
    if (args.skip_download or args.step in ['monthly', 'quarterly']) and not args.excel_file:
        logger.error("❌ Excel file path is required when using --skip-download or individual steps")
        parser.print_help()
        sys.exit(1)
    
    if args.skip_download and not Path(args.excel_file).exists():
        logger.error(f"❌ Excel file not found: {args.excel_file}")
        sys.exit(1)
    
    # Initialize orchestrator
    try:
        orchestrator = CCRSIPipelineOrchestrator(output_folder=args.output_folder)
    except Exception as e:
        logger.error(f"❌ Failed to initialize orchestrator: {e}")
        sys.exit(1)
    
    # Run pipeline or individual step
    try:
        if args.step:
            # Run individual step
            result = orchestrator.run_individual_step(args.step, args.excel_file)
        else:
            # Run full pipeline
            result = orchestrator.run_full_pipeline(
                skip_download=args.skip_download,
                excel_file_path=args.excel_file
            )
        
        # Exit with appropriate code
        if result.get("pipeline_success") or result.get("success"):
            logger.info("🎉 Pipeline execution completed successfully!")
            sys.exit(0)
        else:
            logger.error("❌ Pipeline execution failed")
            sys.exit(1)
            
    except KeyboardInterrupt:
        logger.info("❌ Pipeline cancelled by user")
        sys.exit(1)
    except Exception as e:
        logger.error(f"💥 Unexpected error: {e}")
        if args.verbose:
            logger.debug(traceback.format_exc())
        sys.exit(1)


# Convenience functions for programmatic usage
def run_full_pipeline(output_folder: str = "./output", skip_download: bool = False, excel_file_path: Optional[str] = None) -> Dict[str, Any]:
    """
    Run the complete CCRSI pipeline programmatically
    
    Args:
        output_folder: Directory for output files
        skip_download: Skip download and use existing file
        excel_file_path: Path to existing Excel file
    
    Returns:
        Pipeline execution results
    """
    orchestrator = CCRSIPipelineOrchestrator(output_folder)
    return orchestrator.run_full_pipeline(skip_download, excel_file_path)


def run_download_only(output_folder: str = "./output") -> Dict[str, Any]:
    """Run only the download step"""
    orchestrator = CCRSIPipelineOrchestrator(output_folder)
    return orchestrator.run_individual_step("download")


def run_monthly_extraction_only(excel_file_path: str, output_folder: str = "./output") -> Dict[str, Any]:
    """Run only the monthly extraction step"""
    orchestrator = CCRSIPipelineOrchestrator(output_folder)
    return orchestrator.run_individual_step("monthly", excel_file_path)


def run_quarterly_extraction_only(excel_file_path: str, output_folder: str = "./output") -> Dict[str, Any]:
    """Run only the quarterly extraction step"""
    orchestrator = CCRSIPipelineOrchestrator(output_folder)
    return orchestrator.run_individual_step("quarterly", excel_file_path)


if __name__ == "__main__":
    main()
import os
import re
import pdfplumber
import pandas as pd
from datetime import datetime
from dateutil import parser
import pytesseract
from PIL import Image
import logging
firom openpyxl import load_workbook
from openpyxl.styles mport Font, PatternFill, Border, Side, Alignment
import fuzzywuzzy
from fuzzywuzzy import fuzz
from fuzzywuzzy import process
import concurrent.futures
from functools import lru_cache
import csv
import tempfile
import unicodedata
import io
from pathlib import Path
import json
import pickle
from collections import defaultdict

# Set up logging
logging.basicConfig(level=logging.INFO,
                   format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class VendorTrainingSystem:
    """
    Advanced vendor-specific training system that learns invoice formats
    and creates vendor-specific extraction templates.
    """
    
    def __init__(self, training_data_path="vendor_training_data.json"):
        self.training_data_path = training_data_path
        self.vendor_templates = {}
        self.load_training_data()
    
    def load_training_data(self):
        """Load existing vendor training data"""
        try:
            if os.path.exists(self.training_data_path):
                with open(self.training_data_path, 'r') as f:
                    self.vendor_templates = json.load(f)
                logger.info(f"Loaded training data for {len(self.vendor_templates)} vendors")
        except Exception as e:
            logger.warning(f"Could not load training data: {e}")
            self.vendor_templates = {}
    
    def save_training_data(self):
        """Save vendor training data"""
        try:
            with open(self.training_data_path, 'w') as f:
                json.dump(self.vendor_templates, f, indent=2)
            logger.info(f"Saved training data for {len(self.vendor_templates)} vendors")
        except Exception as e:
            logger.error(f"Could not save training data: {e}")
    
    def analyze_invoice_structure(self, text, vendor_name):
        """
        Analyze the structure of an invoice to identify patterns
        """
        lines = text.split('\n')
        structure = {
            'total_lines': len(lines),
            'non_empty_lines': len([l for l in lines if l.strip()]),
            'line_patterns': [],
            'field_locations': {},
            'date_patterns': [],
            'amount_patterns': [],
            'invoice_patterns': []
        }
        
        # Analyze each line for patterns
        for i, line in enumerate(lines):
            line = line.strip()
            if not line:
                continue
                
            line_info = {
                'line_number': i,
                'content': line,
                'length': len(line),
                'has_date': bool(re.search(r'\d{1,2}[-/]\d{1,2}[-/]\d{2,4}', line)),
                'has_amount': bool(re.search(r'\$[\d,]+\.?\d*', line)),
                'has_invoice_num': bool(re.search(r'(?i)invoice|inv|#', line)),
                'word_count': len(line.split())
            }
            structure['line_patterns'].append(line_info)
            
            # Look for specific field patterns
            if re.search(r'(?i)invoice\s*(?:number|#)', line):
                structure['field_locations']['invoice_header'] = i
            if re.search(r'(?i)date', line):
                structure['field_locations']['date_header'] = i
            if re.search(r'(?i)total|amount\s*due', line):
                structure['field_locations']['total_header'] = i
            if re.search(r'(?i)bill\s*to|customer', line):
                structure['field_locations']['customer_header'] = i
        
        return structure
    
    def extract_field_patterns(self, text, known_values):
        """
        Extract patterns for specific fields based on known correct values
        """
        patterns = {}
        lines = text.split('\n')
        
        for field, value in known_values.items():
            if not value:
                continue
                
            patterns[field] = []
            
            # Find lines containing the known value
            for i, line in enumerate(lines):
                if str(value).lower() in line.lower():
                    # Extract the pattern around this value
                    context_before = lines[max(0, i-2):i] if i > 0 else []
                    context_after = lines[i+1:min(len(lines), i+3)] if i < len(lines)-1 else []
                    
                    pattern_info = {
                        'line_number': i,
                        'line_content': line,
                        'context_before': context_before,
                        'context_after': context_after,
                        'position_in_line': line.lower().find(str(value).lower()),
                        'regex_pattern': self._generate_regex_for_value(line, str(value))
                    }
                    patterns[field].append(pattern_info)
        
        return patterns
    
    def _generate_regex_for_value(self, line, value):
        """Generate a regex pattern for extracting similar values from similar lines"""
        # Escape special regex characters in the value
        escaped_value = re.escape(value)
        
        # Create a flexible pattern based on the line structure
        pattern = line.replace(value, r'([A-Za-z0-9\-/\.\$,\s]+)')
        pattern = re.escape(pattern).replace(r'\([A-Za-z0-9\-/\.\$,\s]+\)', r'([A-Za-z0-9\-/\.\$,\s]+)')
        
        return pattern
    
    def train_vendor(self, vendor_name, training_invoices):
        """
        Train the system on multiple invoices from a specific vendor
        
        Args:
            vendor_name: Name of the vendor
            training_invoices: List of tuples (pdf_path, known_data_dict)
        """
        logger.info(f"Training vendor: {vendor_name} with {len(training_invoices)} invoices")
        
        if vendor_name not in self.vendor_templates:
            self.vendor_templates[vendor_name] = {
                'structures': [],
                'field_patterns': defaultdict(list),
                'extraction_rules': {},
                'confidence_scores': {},
                'training_count': 0
            }
        
        template = self.vendor_templates[vendor_name]
        
        for pdf_path, known_data in training_invoices:
            try:
                # Extract text from training invoice
                with pdfplumber.open(pdf_path) as pdf:
                    text = '\n'.join([page.extract_text() or '' for page in pdf.pages])
                
                # Analyze structure
                structure = self.analyze_invoice_structure(text, vendor_name)
                template['structures'].append(structure)
                
                # Extract field patterns
                field_patterns = self.extract_field_patterns(text, known_data)
                for field, patterns in field_patterns.items():
                    template['field_patterns'][field].extend(patterns)
                
                template['training_count'] += 1
                
            except Exception as e:
                logger.error(f"Error training on {pdf_path}: {e}")
        
        # Generate extraction rules from patterns
        self._generate_extraction_rules(vendor_name)
        self.save_training_data()
        
        logger.info(f"Completed training for {vendor_name}")
    
    def _generate_extraction_rules(self, vendor_name):
        """Generate optimized extraction rules from training patterns"""
        template = self.vendor_templates[vendor_name]
        rules = {}
        
        # Analyze field patterns to create rules
        for field, patterns in template['field_patterns'].items():
            if not patterns:
                continue
                
            # Find most common patterns
            line_numbers = [p['line_number'] for p in patterns]
            regex_patterns = [p['regex_pattern'] for p in patterns if p['regex_pattern']]
            
            # Create rule based on most common patterns
            if line_numbers:
                avg_line = sum(line_numbers) / len(line_numbers)
                line_range = (min(line_numbers), max(line_numbers))
                
                rules[field] = {
                    'preferred_line_range': line_range,
                    'average_line': avg_line,
                    'regex_patterns': list(set(regex_patterns)),
                    'confidence': len(patterns) / template['training_count'] if template['training_count'] > 0 else 0
                }
        
        template['extraction_rules'] = rules
    
    def extract_with_vendor_template(self, vendor_name, text, pdf_path):
        """
        Extract data using vendor-specific template if available
        """
        if vendor_name not in self.vendor_templates:
            return None
        
        template = self.vendor_templates[vendor_name]
        extraction_rules = template.get('extraction_rules', {})
        
        if not extraction_rules:
            return None
        
        extracted_data = {}
        lines = text.split('\n')
        
        for field, rule in extraction_rules.items():
            if rule['confidence'] < 0.3:  # Skip low-confidence rules
                continue
            
            value = None
            
            # Try extraction within the preferred line range
            start_line = max(0, int(rule['preferred_line_range'][0]) - 2)
            end_line = min(len(lines), int(rule['preferred_line_range'][1]) + 2)
            
            search_lines = lines[start_line:end_line]
            
            # Try each regex pattern
            for pattern in rule['regex_patterns']:
                try:
                    for line in search_lines:
                        match = re.search(pattern, line)
                        if match and match.groups():
                            candidate = match.group(1).strip()
                            if self._validate_field_value(field, candidate):
                                value = candidate
                                break
                    if value:
                        break
                except Exception:
                    continue
            
            if value:
                extracted_data[field] = value
        
        return extracted_data if extracted_data else None
    
    def _validate_field_value(self, field, value):
        """Validate extracted field value"""
        if not value or len(value.strip()) == 0:
            return False
        
        # Field-specific validation
        if field == 'invoice_number':
            return bool(re.search(r'\d', value)) and len(value) < 50
        elif field == 'date':
            return bool(re.search(r'\d{1,2}[-/]\d{1,2}[-/]\d{2,4}', value))
        elif field == 'amount':
            return bool(re.search(r'[\d,]+\.?\d*', value.replace('$', '')))
        elif field == 'vendor':
            return len(value) > 2 and len(value) < 100
        
        return True
    
    def get_vendor_confidence(self, vendor_name):
        """Get confidence score for a vendor's template"""
        if vendor_name not in self.vendor_templates:
            return 0.0
        
        template = self.vendor_templates[vendor_name]
        training_count = template.get('training_count', 0)
        
        if training_count == 0:
            return 0.0
        
        # Base confidence on training count and rule quality
        base_confidence = min(training_count / 5.0, 1.0)  # Max at 5 training examples
        
        # Adjust based on extraction rule quality
        rules = template.get('extraction_rules', {})
        if rules:
            avg_rule_confidence = sum(rule.get('confidence', 0) for rule in rules.values()) / len(rules)
            return base_confidence * avg_rule_confidence
        
        return base_confidence * 0.5  # Lower if no good rules

class FuzzyMatcher:
    def __init__(self, choices):
        self.choices = list(choices)
        # Create a set of lowercase choices for exact matching
        self.choices_lower = {choice.lower(): choice for choice in choices}
        
    @lru_cache(maxsize=1000)
    def find_best_match(self, query, min_score=80):
        """Cached fuzzy matching with exact match optimization"""
        if not query:
            return None, 0
            
        # Try exact match first (case insensitive)
        query_lower = query.lower()
        if query_lower in self.choices_lower:
            return self.choices_lower[query_lower], 100
            
        # Try fuzzy matching only if exact match fails
        best_match = process.extractOne(query, self.choices, scorer=fuzz.token_sort_ratio)
        if best_match and best_match[1] >= min_score:
            return best_match[0], best_match[1]
            
        return None, 0

class PDFProcessor:
    """Separate class to handle PDF processing with better error handling"""
    
    def __init__(self):
        self._text_cache = {}
    
    def _sanitize_text(self, text):
        """Clean and normalize text to handle encoding issues"""
        if not text:
            return ""
        
        # Normalize unicode characters
        text = unicodedata.normalize('NFKD', text)
        
        # Replace problematic characters
        text = re.sub(r'[^\x00-\x7F]+', ' ', text)  # Remove non-ASCII
        text = re.sub(r'\s+', ' ', text)  # Normalize whitespace
        
        return text.strip()
    
    def _extract_page_text(self, page):
        """Extract text from a single page with better error handling"""
        try:
            # First try normal text extraction
            text = page.extract_text() or ""
            if not text.strip():
                # Convert page to image with error handling
                try:
                    pix = page.to_image()
                    img = pix.original
                    text = pytesseract.image_to_string(img)
                except Exception as e:
                    logger.warning(f"OCR failed: {str(e)}, trying alternative method")
                    # Alternative: Try direct PDF rendering
                    try:
                        img = Image.frombytes("RGB", 
                                            [page.width, page.height],
                                            page.get_pixmap().samples)
                        text = pytesseract.image_to_string(img)
                    except Exception as e2:
                        logger.error(f"All text extraction methods failed: {str(e2)}")
                        return ""
            
            return self._sanitize_text(text)
        except Exception as e:
            logger.error(f"Error extracting text from page: {str(e)}")
            return ""
    
    def extract_text(self, pdf_path):
        """Extract text from PDF with comprehensive error handling"""
        if pdf_path in self._text_cache:
            return self._text_cache[pdf_path]
        
        try:
            # Try opening with pdfplumber
            with pdfplumber.open(pdf_path) as pdf:
                with concurrent.futures.ThreadPoolExecutor() as executor:
                    texts = list(executor.map(self._extract_page_text, pdf.pages))
                text = "\n\n".join(filter(None, texts))
                
                if not text.strip():
                    logger.warning(f"No text extracted from {pdf_path}, trying alternative method")
                    # If no text was extracted, try alternative PDF library
                    import fitz  # PyMuPDF
                    doc = fitz.open(pdf_path)
                    texts = []
                    for page in doc:
                        pix = page.get_pixmap()
                        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                        texts.append(pytesseract.image_to_string(img))
                    text = "\n\n".join(filter(None, texts))
                    doc.close()
                
                self._text_cache[pdf_path] = text
                return text
        except Exception as e:
            logger.error(f"Error processing PDF {pdf_path}: {str(e)}")
            return ""

class ExcelBatchProcessor:
    """Handles batch processing of Excel updates"""
    
    def __init__(self, excel_path):
        self.excel_path = excel_path
        self.temp_csv = None
        self.batch = []
        self.column_mapping = {
            'Reference': 0,
            'Invoice #': 1,
            'Vendor': 2,
            'Vendor ID': 3,
            'Subsidiary': 4,
            'Subsidiary ID': 5,
            'Date': 6,
            'Expense Account': 7,
            'Accnt ID': 8,
            'Terms': 9,
            'Memo': 10,
            'Amount': 11,
            'NOTE': 12,
            'Uploaded?': 13
        }
    
    def _sanitize_value(self, value):
        """Clean and validate values for Excel"""
        if value is None:
            return ""
        
        # Convert to string and clean
        value = str(value)
        value = unicodedata.normalize('NFKD', value)
        value = re.sub(r'[^\x00-\x7F]+', '', value)
        
        # Handle special characters that Excel doesn't like
        value = value.replace('\x00', '')
        
        # Limit length to avoid Excel issues
        if len(value) > 32000:  # Excel cell limit
            value = value[:32000]
        
        return value
    
    def add_to_batch(self, data):
        """Add a row to the batch"""
        # Sanitize all values
        clean_data = {k: self._sanitize_value(v) for k, v in data.items()}
        self.batch.append(clean_data)
    
    def _create_temp_csv(self):
        """Create a temporary CSV file for batch processing"""
        if not self.temp_csv:
            self.temp_csv = tempfile.NamedTemporaryFile(mode='w', newline='', suffix='.csv', delete=False)
            writer = csv.DictWriter(self.temp_csv, fieldnames=self.column_mapping.keys())
            writer.writeheader()
        return self.temp_csv
    
    def process_batch(self):
        """Process all accumulated records in batch"""
        if not self.batch:
            return
        
        try:
            # Write to temporary CSV
            temp_csv = self._create_temp_csv()
            writer = csv.DictWriter(temp_csv, fieldnames=self.column_mapping.keys())
            for row in self.batch:
                writer.writerow(row)
            temp_csv.flush()
            
            # Read the workbook
            workbook = load_workbook(self.excel_path)
            sheet = workbook['Master']
            
            # Find the first empty row
            row = 1
            while sheet.cell(row=row, column=1).value is not None:
                row += 1
            
            # Read CSV and update Excel
            with open(temp_csv.name, 'r', newline='') as csvfile:
                reader = csv.DictReader(csvfile)
                for data in reader:
                    # Copy formatting from the row above
                    for col in range(1, 15):
                        source_cell = sheet.cell(row=row-1, column=col)
                        target_cell = sheet.cell(row=row, column=col)
                        
                        if source_cell.has_style:
                            target_cell.font = Font(
                                name=source_cell.font.name,
                                size=source_cell.font.size
                            )
                            target_cell.border = Border(
                                left=source_cell.border.left,
                                right=source_cell.border.right,
                                top=source_cell.border.top,
                                bottom=source_cell.border.bottom
                            )
                            target_cell.alignment = Alignment(
                                horizontal=source_cell.alignment.horizontal,
                                vertical=source_cell.alignment.vertical
                            )
                            target_cell.number_format = source_cell.number_format
                    
                    # Write data
                    for field, column in self.column_mapping.items():
                        cell = sheet.cell(row=row, column=column + 1)
                        value = data.get(field)
                        
                        if field == 'Amount' and value:
                            try:
                                value = float(value.replace('$', '').replace(',', ''))
                                cell.value = value
                                cell.number_format = '#,##0.00'
                            except ValueError:
                                cell.value = value
                        elif field == 'Date' and value:
                            try:
                                cell.value = value
                                cell.number_format = 'm/d/yy'
                            except ValueError:
                                cell.value = value
                        else:
                            cell.value = value
                    
                    row += 1
            
            # Save the workbook
            workbook.save(self.excel_path)
            logger.info(f"Successfully updated Excel file with {len(self.batch)} records")
            
            # Clear the batch
            self.batch = []
            
        except Exception as e:
            logger.error(f"Error processing batch: {str(e)}")
        finally:
            # Clean up temporary file
            if self.temp_csv:
                self.temp_csv.close()
                try:
                    os.unlink(self.temp_csv.name)
                except:
                    pass
                self.temp_csv = None

class InvoiceProcessor:
    def __init__(self, excel_path):
        self.excel_path = excel_path
        self.pdf_processor = PDFProcessor()
        self.excel_processor = ExcelBatchProcessor(excel_path)
        self.vendor_training_system = VendorTrainingSystem()
        self.required_fields = [
            'Reference',
            'Invoice #',
            'Vendor',
            'Vendor ID',
            'Subsidiary',
            'Subsidiary ID',
            'Date',
            'Expense Account',
            'Accnt ID',
            'Terms',
            'Memo',
            'Amount',
            'NOTE',
            'Uploaded?'
        ]

        # Add vendor mapping
        self.vendor_mapping = {
            '1 Way Landscape, LLC': 1465,
            '10 County Title & Escrow, Inc.': 1,
            '281 Pump Service': 1466,
            '3G CNG': 2,
            '3Machado Dairy Biogas LLC': 3,
            '4Creeks Civil Engineering': 4,
            '4D Industries Inc': 5,
            '4K Dairy Family Partnership': 1467,
            '4Leg Energy Solutions LLC': 6,
            '84 Recycling': 1386,
            '845 Plaza Partnership LLC': 7,
            'A & V Concrete Finishers LLC': 10,
            'A D & J Roll Off Dumpster Service': 1275,
            'A&M Compressors, Inc.': 8,
            'A&R Farms': 9,
            'A+ Storage Containers': 12,
            'A.S. Danielson\'s Inc': 11,
            'A1 Development Solutions': 1138,
            'AAA Fiberglass Services': 1468,
            'AAA Quality Services': 1436,
            'Aaron Fox': 13,
            'ABC Fire & Safety, Inc.': 14,
            'ABD Insurance & Financial Services': 1469,
            'ABD Insurance and Financial Services, Inc': 15,
            'Abigail Heeringa': 990,
            'Abundant Life': 16,
            'AC Electric Motor Service': 17,
            'Acacia Tree Services, LLC': 18,
            'ACI Mechanical & HVAC': 19,
            'Acme Electric': 1140,
            'ACME Electric Company': 20,
            'Acquaecoremedy - USA': 21,
            'ACS Instrumentation & Valves, Inc.': 22,
            'Action Blower & Equipment Inc': 1470,
            'Acuantia, Inc': 1151,
            'AdamLabs, Inc.': 23,
            'Advanced Fire & Safety, Inc': 24,
            'Advanced House Leveling': 1425,
            'Advanced Hydraulics': 1456,
            'Advanced Industrial Services': 25,
            'Advanced Micro Instruments, Inc. (AMI)': 26,
            'AECA': 27,
            'Aerzen': 1384,
            'Ag Expo Prayer Breakfast': 28,
            'AG Power Development, LLC': 29,
            'Agri-Valley Irrigation, LLC': 31,
            'Agricultural Energy Consumers Assoc': 30,
            'Agru America, Inc.': 32,
            'Ahern & Sons Plumbing, Inc.': 33,
            'Ahlem Farms Jerseys': 34,
            'Air Experts Heating & Air Conditioning': 35,
            'Air Liquide Advanced Technologies, US LLC': 36,
            'Air Liquide Advanced Technology': 1407,
            'Air Regulations Consulting': 37,
            'Air Treatment Corporation': 1471,
            'AirFlair': 38,
            'Airoso Dairy': 39,
            'Airoso Dairy Farms': 1472,
            'Albers Manure Handling Systems, Inc': 1473,
            'Alejandro Perez': 991,
            'Algas-SDI': 1228,
            'All American Carpet Care': 40,
            'All Drone Solutions': 41,
            'All-Phase Electric Supply': 42,
            'ALL-TEX Pipe and Supply': 1474,
            'Allen\'s Tri-State Mechanical': 1475,
            'Alliance for the Future of Agriculture': 43,
            'Alliant Energy / Wisconsin Power & Light': 44,
            'Allied Electronics Inc': 45,
            'Allied Power Products (Columbia)': 1476,
            'Allied Weed Control': 46,
            'Almar Professional Land Services': 1477,
            'Alpha Electric': 1314,
            'ALS Environmental': 1478,
            'ALS Group USA, Corp': 47,
            'AlsoEnergy Inc': 48,
            'Altura Engineering & Design, LLC': 49,
            'Alvarez Electrical & Dairy Services': 1479,
            'Amacs': 1182,
            'Amanda K Lang': 992,
            'Amanda Keene Lang': 1480,
            'Amarillo Testing and Engineering': 1148,
            'Amazon': 1481,
            'American Ag Aviation Inc': 50,
            'American Cane Rental': 1429,
            'American Carbon Registry': 51,
            'American construction rental and supply': 1457,
            'American Crane Rental, Inc.': 52,
            'American Heart Association': 53,
            'American Incorporated': 54,
            'American Industrial Equip, LLC': 1328,
            'American Portable Storage': 55,
            'American Precast Concrete, Inc.': 56,
            'American Valley Waste Oil': 57,
            'AMI Supply Inc': 1419,
            'Amy Harmon': 58,
            'AnalyticsShopcom': 1482,
            'Anderle CPA PLLC': 59,
            'Anderson\'s Crane Services, LLC': 1433,
            'Anixter Inc': 1360,
            'Antaira Technologies': 61,
            'Anthony M Green Jr': 62,
            'Anthony\'s Laser Leveling': 63,
            'Anzco Industrial LLC': 64,
            'Apex Drilling': 1301,
            'Apex Underground Supply': 65,
            'Applegate Teeples Drilling Company, Inc.': 66,
            'Applied Compression Systems': 1306,
            'Applied Gas, Inc.': 67,
            'Applied Industrial Technologies': 68,
            'Applied Process Cooling Co (APCCO)': 69,
            'Applus RTD USA, Inc.': 70,
            'Applus+': 1283,
            'APX, inc': 71,
            'ARC LLC': 1316,
            'Ardent Services LLC': 1483,
            'Argus Media, Inc': 72,
            'Arizona Department of Revenue': 73,
            'Arizona Public Service (APS)': 1484,
            'Arthofer & Tonkin Law Offices': 74,
            'Asbury Environmental Services (World Oil)': 75,
            'Ashcraft Company': 1374,
            'Ashcroft': 76,
            'Asher Power LLC': 1143,
            'Ashworth Leininger Group': 77,
            'Asplundh Engineering Associates PC': 79,
            'ASR Engineering': 1292,
            'Associated Design and Engineering': 1284,
            'AT&E, Inc.': 82,
            'AT&T, Inc.': 83,
            'Atlantic Blowers': 84,
            'Atlas Copco': 1485,
            'Atlas Technical Consultants, LLC': 1329,
            'Atmos Pipeline - Texas': 1446,
            'Atmospheric Analysis & Consulting': 85,
            'Augusta Fiberglass': 1394,
            'Auto Park Ford': 86,
            'Auto-Biz LLC': 87,
            'AutomationDirect.com, Inc.': 88,
            'Ava Van Warmerdam': 89,
            'Avcraft Inc': 90,
            'Avensys Solutions Inc.': 1278,
            'AVFuel': 91,
            'AvidWater': 1199,
            'Axens Solutions': 93,
            'Axner Excavating, Inc': 94,
            'AZ Locators LLC': 95,
            'Azevedo Electric Inc': 96,
            'BA Solutions LLC': 97,
            'Badger Bearing PTP Inc.': 1324,
            'Badger Daylight': 1268,
            'Bailiff Enterprises, Inc': 1487,
            'Baird Holm LLP': 99,
            'Bajada Geosciences, Inc': 1488,
            'Baker Hughes': 1489,
            'Bakker Consulting': 100,
            'Bank of Stockton': 101,
            'Bar None Dairy': 102,
            'Barcellos Farms': 1421,
            'Barnes Welding Supply - Visalia': 103,
            'Bates Welding, INC': 104,
            'BATS Traffic Solutions': 1318,
            'Battery Systems': 105,
            'Battery Systems of Redding': 106,
            'Bay Area Fastrak': 107,
            'Bay Area Traffic Solutions': 1344,
            'Beckwith Electrical Co': 109,
            'Belman Bros Tires': 110,
            'Berea Automotive': 111,
            'Best Environmental': 112,
            'Bethel Church of Redding': 113,
            'BGC Environmental Brokerage Services': 114,
            'BHJ Bay City Screw & Bolt': 115,
            'Big Elk': 1490,
            'Big Time Pest Control': 116,
            'Big Valley Sanitation, Inc.': 117,
            'Bioenergy Association of California': 118,
            'Biogas Engineering': 1241,
            'Biogas Engineering, Inc': 119,
            'BIOGEST America Inc': 1491,
            'BioStar Renewables, LLC': 1492,
            'Biotechnology Innovation Organization': 120,
            'Birdhouse Framing Construction': 1248,
            'BJ Shipping Container': 1250,
            'Bjornson Law Offices': 121,
            'Blue Sage Services LLC': 1132,
            'Blue Sky Dairy Biogas, LLC': 122,
            'Blue Sky Environmental, Inc': 123,
            'BNSF Railway Co.': 124,
            'Borges Irrigation Systems LLC': 125,
            'Bovee Environmental Management, Inc.': 126,
            'Boyd Engineering Supply Co': 1495,
            'Boys & Girls Club of Brooks County': 127,
            'BPS': 128,
            'BPS Supply Group': 129,
            'Bradsby Group': 130,
            'Braised Kitchen': 131,
            'Brandon & Clark Inc': 1496,
            'Brandon Price': 993,
            'Branom Instrument Company': 132,
            'Bre Ella Farms Inc': 1497,
            'Brenntag Southwest Inc': 1498,
            'Brentt Morlan': 133,
            'Brian Hooker': 994,
            'Brinkeknit': 134,
            'Brinkman & Sons Spreading, Inc': 1499,
            'Brisco Enterprises Inc': 1235,
            'Brittany Torres': 995,
            'BRM Enterprises, Inc.': 1376,
            'Broadwell Energy': 135,
            'Bronco Pump and Power Company': 1257,
            'Brooksco Dairy LLC': 351,
            'BRVIMAS Consulting Services, Inc.': 1356,
            'Bryan Company Demolition Inc': 1500,
            'BSK Associates': 137,
            'Buckeye Fabricating': 138,
            'Buffalo County of Deeds': 1192,
            'Built Wright Construction': 1842,
            'Bullseye Portable Restrooms LLC': 139,
            'Burse Surveying and Engineering, Inc.': 1256,
            'Busch LLC': 1835,
            'Butler County Register of Deeds': 141,
            'Butler Public Power District': 142,
            'Butte Irrigation, Inc': 1501,
            'C&B Equipment Midwest': 143,
            'CA Dept of Tax and Fee Administration': 144,
            'CA Water Boards': 1502,
            'CAD Masters Inc': 145,
            'CAEATFA': 146,
            'Cal Poly Animal Science Department': 147,
            'Cal Poly ASI - Dairy Club': 148,
            'CAL Ranch Burley': 1458,
            'Cal Valley Construction': 1334,
            'Caleb Callison': 996,
            'Caleb Diehl': 997,
            'Caleb Marmolejo': 998,
            'Calgon Carbon Corporation': 150,
            'Calgren Dairy Fuels, LLC': 151,
            'Calgren Renewable Fuels, LLC': 1156,
            'California Chemical': 152,
            'California Commercial Fence': 1245,
            'California Compression': 154,
            'California Controlled Atmosphere': 155,
            'California Creamery Operators Association': 156,
            'California Dairy Sustainability Summit': 157,
            'California Department of Fish & Wildlife': 158,
            'California Department of Fish and Wildlife': 1503,
            'California Department of Tax and Fee Admi': 159,
            'California DMV': 160,
            'California Energy Exchange Corp.': 161,
            'California Energy Exchange Corperation': 1504,
            'California Hydronics Corporation (CHC)': 162,
            'California Safety Company, Inc.': 163,
            'California State Disbursement Unit': 164,
            'California Waste Recovery': 1506,
            'California Water Boards': 165,
            'California Water Service': 166,
            'Caltrans': 167,
            'Caltrol': 1507,
            'Cameron Cates': 168,
            'Campos EPC': 1508,
            'CaraStone, LLP': 169,
            'Carboncure Technologies Inc.': 1509,
            'Cardoso Ag Services Inc.': 170,
            'Cardoza and Cardoza Farms Inc.': 1410,
            'Cardoza Company': 1391,
            'Care Pregnancy Resource Center': 171,
            'Carols Lock': 999,
            'Carr, Kennedy, Peterson & Frost, A Law Co': 172,
            'Carrie Kimmell': 1000,
            'Cascade Theatre': 173,
            'Case Anker (Poplar Dairy)': 1340,
            'Cassie Hawkins': 1001,
            'Cate Industrial': 1208,
            'Cavanaugh & Associates': 1418,
            'Cavcon Inc.': 174,
            'CED Redding, CA': 175,
            'CED/All-Phase Medallion - Fresno': 176,
            'CEI Community Electric Inc': 1510,
            'Central Industrial Automation, LLC': 177,
            'Central Irrigation': 1262,
            'Central Irrigation Tulare LLC': 178,
            'Central Plains Dairy Association': 179,
            'Central Valley Christian School FFA': 180,
            'Central Valley Concrete Inc': 181,
            'Central Valley Disposal': 182,
            'Central Valley Portables, Inc.': 1237,
            'Central Valley Roll-Off & Recycling': 183,
            'Centric Consulting LLC': 184,
            'Centrinel LLC': 185,
            'Chapel Street Environmental II, LLC': 186,
            'Charity Osorio': 1002,
            'Charter Communications': 187,
            'Chicago Title Company': 188,
            'Chipponeri Electric': 1357,
            'Chipponeri Electric, Inc.': 189,
            'Chowchilla Water District': 1511,
            'Chris A Rivera': 1003,
            'Christianson PLLP': 190,
            'Christina Mobile Notary': 1274,
            'Christophe Howell-Kelley': 1004,
            'Christopher Weaver': 1005,
            'Chromalox': 1437,
            'Circle B Measurement & Fabrication, LLC': 1368,
            'Circle C Equipment': 193,
            'Circle T Pipelining': 1426,
            'Circuit Breaker Sales Co, Inc': 1345,
            'CirrusOps': 195,
            'Cisco Equipment': 1512,
            'City of Lancaster': 196,
            'City of Redding': 197,
            'City of Visalia': 198,
            'Clarity HR Consulting': 199,
            'Clark Pest Control': 200,
            'Clean Energy Renewable Fuels (Vendor)': 201,
            'Cleaver-Brooks': 1513,
            'Climate Action Reserve': 202,
            'CM Aviation': 203,
            'CNA Surety': 204,
            'CNG Direct Inc': 1141,
            'Coalition for Renewable Natural Gas, Inc.': 205,
            'COD Sales': 206,
            'Coelho & Sons': 207,
            'Coker Pump and Equipment Company': 1514,
            'CoLabs Holdings LLC': 208,
            'Cole Industrial': 1348,
            'Cole Notary': 209,
            'Cole-Parmer': 1516,
            'Comanche County': 1271,
            'Comanche Electric Cooperative (CECA)': 210,
            'ComAp LLC': 211,
            'Community Electric, Inc': 212,
            'Complete Comfort, Inc': 213,
            'Compliance Signs': 1517,
            'Compliance Works, LLC': 214,
            'Compressor World LLC': 1518,
            'Connected Electric': 215,
            'Conner Industries': 1449,
            'Consolidated Electrical Distributors, Inc': 216,
            'Consolidated Testing Laboratories, Inc.': 1373,
            'Container Rentals': 218,
            'Copeland Industrial AKA Vilter Manufacturing LLC': 1343,
            'Copperhead Industries': 1519,
            'Copy Cats': 220,
            'Corcoran Irrigation District': 1520,
            'Cornerstone Bank': 221,
            'Cornerstone Dairy': 222,
            'Cornhusker Irrigation, Inc.': 223,
            'Cornucopia Enterprises': 224,
            'County of Kings': 226,
            'County of Sacramento': 227,
            'County of Tulare': 1521,
            'Coyle Supply': 1226,
            'CPCFA Funds': 229,
            'Cranes Waste Oil Inc': 230,
            'Cream of the Crop': 1522,
            'Creative Asphalt Inc': 231,
            'Creel Pump, Inc.': 232,
            'Crown Services Corporation': 233,
            'Crume Sales, Inc': 1524,
            'CSU Stanislaus': 234,
            'CT Corporation': 235,
            'CTi Controltech': 236,
            'Cummins Generator Technologies Americas I': 237,
            'Current Electric and Service': 1525,
            'CVC Mother\'s Club': 238,
            'CVDRMP': 1526,
            'D & T Farms': 240,
            'D&E Construction': 241,
            'D.H. Scott & Company, LLP': 242,
            'Daily Energy Insider': 1707,
            'Dairy Producers of Utah': 1708,
            'Dairywise Lab Services': 1709,
            'DAKOTA LINE ENERGY, LLC': 1710,
            'Dan Freitas Electric Inc.': 1408,
            'Dan Freitas Electric Inc.': 1711,
            'Daniel Callison': 244,
            'Daritech, Inc.': 1393,
            'Daritech, Inc.': 1712,
            'Daryl Maas': 1006,
            'Data Point Engineering': 1168,
            'Dave\'s Concrete Construction': 1170,
            'David Buie': 1007,
            'David Evans and Associates Inc': 245,
            'David te Velde': 1008,
            'Davis Family Dairies': 1713,
            'Davis Geomatics': 1462,
            'Davis Wright Tremaine LLP': 246,
            'Dawson Co': 247,
            'Dayforce US, Inc.': 248,
            'DC Inspections': 1714,
            'DCServices': 249,
            'De Boer Dairy': 250,
            'De Jager Dairy North': 251,
            'De Leo Welding': 1715,
            'De Novo Pacific': 252,
            'Deaf Smith Electric Co-Op, Inc.': 1716,
            'Deaf Smith Electric Co-Op, Inc.': 1190,
            'Deans & Homer': 253,
            'deBoom & Associates': 254,
            'Decade Energy, LLC': 1717,
            'Delaware Division of Corporations': 255,
            'Delaware Secretary of State': 256,
            'Deluxe': 257,
            'DemTech Services, INC.': 1718,
            'Den-K Holsteins Inc': 1719,
            'Denney Electric': 258,
            'Department of Ecology Cashiering Unit': 259,
            'Department of Environmental Quality': 260,
            'Department of Motor Vehicles': 261,
            'Department of Transportation': 262,
            'Desert West Land Surveys, P.C.': 263,
            'DG Energy, LLC': 1720,
            'DGA Engineering': 1311,
            'Diamond J Custom Farming, Inc': 1353,
            'Diamond M Land Management, LLC': 265,
            'Diamond Scientific inc.': 1721,
            'Diamond V': 1722,
            'Diane Peterson': 1009,
            'Dias Law Firm Inc': 1723,
            'Dick\'s': 1403,
            'Diehl\'s Electric': 266,
            'Digested Organics, LLC': 1184,
            'Dinn Bros Inc.': 267,
            'Direct Distributing Inc.': 1724,
            'Direct Distributing Inc.': 1240,
            'Diversified Project Services International (DPSI)': 1725,
            'Dixie Creek Ranch': 1528,
            'Dixon & Associates, Inc': 1726,
            'DMG North': 268,
            'DMT Clear Gas Solutions': 1727,
            'DMT Clear Gas Solutions': 1217,
            'Doda USA Inc': 1728,
            'Doda USA Inc': 269,
            'Dominion Energy': 1729,
            'Donald Bland': 1145,
            'DoorDash, Inc.': 270,
            'Dora\'s Fashion': 271,
            'Dores Ag Services, Inc.': 1441,
            'Double Diamond Dairy': 274,
            'Double Dutch Dairy': 1252,
            'Double Helix Tracking Technologies Pte Lt': 275,
            'Double L Cattle': 276,
            'Double Radius': 1730,
            'DoubleRadius, Inc.': 277,
            'Doug Brunner': 278,
            'Doug De Leo Welding': 1247,
            'Douglas Pipeline Company': 1731,
            'DOWFROST': 1529,
            'Dowling Aaron Incorporated': 1732,
            'Down and Dirty Ditching': 1387,
            'Down Syndrome Association of Central CA': 279,
            'Downey Brand': 280,
            'Drake Controls, LLC': 281,
            'Dreadnought Endeavors Inc': 282,
            'Dresser Meters & Instruments': 1197,
            'Drew Prisaznik\'s Welding, LLC': 1259,
            'Drumgoon Dairy': 1733,
            'Drylet LLC': 1734,
            'Duke Electric Co Inc': 1530,
            'Duncan Chevrolet Co, Inc.': 283,
            'Duncan Co': 1735,
            'Duncan CO (C Corp)': 284,
            'Dungs': 285,
            'Dunn Carney LLP': 286,
            'Dura Crane': 1531,
            'Dura Crane, Inc.': 287,
            'Dutch Masters Electric, INC': 1736,
            'Dutchman Drains & Plumbing Inc.': 288,
            'DVO': 1737,
            'Dwell Interiors, LLC': 289,
            'DXP Enterprises': 1533,
            'E&M Electric Machinery, Inc.': 290,
            'E.I. Aviation LLC': 291,
            'EAC Engineering, Inc': 1424,
            'Eagle Direct Pty. Ltd.': 1534,
            'Eagle Direct Pty. Ltd.': 1738,
            'Eagle Eye Painting': 293,
            'EAN Services, LLC / Enterprise Rent a Car': 294,
            'Easy Canvas Prints': 1739,
            'Easy Cleanups Demolition, Inc.': 295,
            'ECA (Erosion Control Applications) Inc.': 1398,
            'ECA (Erosion Control Applications) Inc.': 1740,
            'EcoEngineers': 296,
            'Ecovapor': 1741,
            'EDCO Disposal': 1742,
            'Eddy Pump': 1743,
            'EDF Energy Services, LLC': 297,
            'Edmac Compressor Parts': 298,
            'EFI USA, LLC': 299,
            'EI Aviation LLC': 1744,
            'Electric Innovations, Inc.': 300,
            'Electric Motor Shop, Inc.': 301,
            'Electrical Wholesale Supply (Twin Falls Branch)': 1745,
            'Electrical Wholesale Supply Co., Inc.': 1746,
            'Element Heating and Cooling': 1281,
            'Eleven Dimes': 1747,
            'Eleven Dimes Welding Co.': 303,
            'Eliseo Guiterrez': 304,
            'Elite Technologies': 1748,
            'Elite Window Tinting': 305,
            'Elkor Technologies Inc.': 1350,
            'Elkor Technologies Inc.': 1749,
            'Elliott Electric Experience': 1535,
            'EMC Planning Group': 1750,
            'Emerson Commercial & Residential Solutions': 1751,
            'Emerson LLLP': 1752,
            'Emerson LLLP': 306,
            'Empire Cat': 1753,
            'EN Drafting & Fabrication, Inc.': 307,
            'Encon Evaporators': 308,
            'Encore Energy Services Inc.': 1754,
            'Endeavor Gold Dairy': 1536,
            'Endress+Hauser Inc.': 309,
            'Endress+Hauser Inc.': 1755,
            'Enerflex Energy Systems, Inc.': 1160,
            'Enerflex Energy Systems, Inc.': 1756,
            'Energy Innovations': 1297,
            'Energy Link Industrial Services, Inc': 311,
            'Energy Operations Management': 1757,
            'ENERGYneering Solutions': 1758,
            'Energyneering Solutions, Inc': 312,
            'Engine, Fuel, & Emissions Eng, Inc': 313,
            'Enmet': 314,
            'Enovity': 315,
            'Enplan': 316,
            'Ensley Brogan': 1010,
            'Enthalpy Analytical': 317,
            'Enviro-Ag Engineering, Inc (EAE)': 318,
            'Environmental Capital Management, LLC': 319,
            'Environmental Capital Mgmt., LLC': 1759,
            'Environmental Capital Mgmt., LLC': 1346,
            'Environmental Fabrics USA, Inc (EFI USA)': 1760,
            'Environmental Planning Partners, Inc.': 322,
            'Envirotech Engineering': 1761,
            'Eric A Te Velde': 1537,
            'Eric Hansen': 1011,
            'Eric Peteron': 1012,
            'Ericsson-Grant, Inc.': 323,
            'ERIKS North America': 324,
            'Erosion Control Applications, Inc': 325,
            'ESCI - Environmental Compliance Services': 326,
            'ESP Surveying, Inc.': 327,
            'EU Automation Inc': 1762,
            'Everest Fuel': 328,
            'Everline': 1763,
            'Everline Compliance, LLC': 329,
            'EVO CNG': 1764,
            'Evolution Markets': 1765,
            'Evonik': 1766,
            'Evonik Corporation': 330,
            'Extended AG Services Inc': 1767,
            'eyewashdirectcom': 1539,
            'F M Ranch': 331,
            'F&A Lagoon Management, Inc.': 332,
            'F&R AG Services, Inc.': 333,
            'Farm Bureau': 334,
            'Farm Credit Services of America': 335,
            'Farm Credit Services of America (FSCA)': 1540,
            'Farwest Corrosion': 1162,
            'Farwest Corrosion Control Co': 337,
            'Fastenal': 338,
            'FasTrack Invoice Processing Dept': 339,
            'FasTrak Violation Processing Department': 340,
            'FC Jerseys Energy, LLC': 341,
            'FedEx': 1768,
            'Fedex Freight': 342,
            'Fees Construction': 1448,
            'Felipe Gonzalez': 1013,
            'Felipe P de Morais': 1014,
            'Fern Oaks Farms': 343,
            'FGL Environmental, Inc.': 344,
            'Fidelity National Title Co.': 1380,
            'Fidelity National Title Co.': 1769,
            'Figueroa Concrete Partners': 346,
            'First American Title': 1215,
            'First American Title Company': 347,
            'First Unum Life Insurance Company': 348,
            'First, Verify': 1770,
            'Fisher Energy Partners, LLC': 349,
            'Five H Farms': 350,
            'Five Points Pipeline, LLC': 1205,
            'Five Rivers Cattle Feeding': 1771,
            'Five Star Custom Spreading, Inc.': 352,
            'Five Stones Holdings': 1772,
            'Floyd J Fernandez': 1015,
            'Floyd Lilly Company': 1286,
            'Fluid Dynamics': 1773,
            'Fluid Gauge Company, Inc': 353,
            'Fluid Power Energy': 1774,
            'FLW Inc.': 354,
            'Fly Away Pest Control, Inc.': 356,
            'FM Jerseys Dairy Biogas LLC': 357,
            'Foiada Land Leveling, LLC': 358,
            'Foley & Lardner LLP': 359,
            'Foothill Fire Protection Inc': 360,
            'Foremost Insurance': 361,
            'Forestry Suppliers': 1775,
            'Formaspace LP': 362,
            'Forsgren Associates Inc': 1541,
            'Fortera': 1776,
            'Fortistar Methane Group': 1777,
            'Forza Site Services': 1542,
            'FOSS General': 1778,
            'Foster Garvey PC': 1163,
            'Foster\'s Pumps, Inc.': 363,
            'Fotonic Corporation': 364,
            'FPZ, Inc.': 1779,
            'FPZ, Inc.': 1188,
            'FR Ag Services Inc': 365,
            'Franchise Tax Board': 366,
            'Frank X. Spencer & Associates, Inc.': 1152,
            'Frank X. Spencer & Associates, Inc.': 1780,
            'Fred Melo Dairy GP': 368,
            'Fresno County': 369,
            'Fresno County Fire Protection District': 1781,
            'Fresno County Recorder': 370,
            'Fresno County Treasurer': 371,
            'Fresno Oxygen/Barnes Welding': 372,
            'Fresno Title Group': 1543,
            'Frito-Lay Inc': 1782,
            'Fronk Oil Company': 1783,
            'Fruit Growers Laboratory, Inc dba FGL Environmental': 1544,
            'Full Circle Jerseys': 1545,
            'Furman Land Surveyors, Inc': 1546,
            'Fusion School of Music': 373,
            'Fyle, Inc.': 374,
            'G & G Operators LTD': 375,
            'G and G Operators': 1784,
            'G E Drywall': 376,
            'G&C Quality Painting, Inc.': 1785,
            'G&C Quality Painting, Inc.': 1166,
            'G&D Chillers': 1172,
            'G&G Operators, LTD.': 1786,
            'G&G Operators, LTD.': 1401,
            'Galco Industrial Electronics, Inc.': 378,
            'Gannett California LocaliQ': 379,
            'Gar Bennett': 1405,
            'GAR Bennett, LLC': 380,
            'Garcia\'s Industrial Insulation, LLC': 1355,
            'Gardner Denver, Inc. / LeROI': 382,
            'Gary Amoth Trucking, INc': 1548,
            'Gary\'s Rent A Can, Inc': 383,
            'Garza Concrete Construction, Inc.': 1438,
            'Garza Concrete Construction, Inc.': 1787,
            'GBI Insulation, Inc.': 1788,
            'GBI Insulation, Inc.': 1289,
            'GEA': 1549,
            'GEA Mechanical Equipment US, Inc': 384,
            'GEM Engineering, Inc': 385,
            'Gen-Tech': 387,
            'Generate Capital': 1789,
            'Generate Galt Digester, LLC': 1790,
            'Generator Services Co.': 1791,
            'Generon': 1792,
            'Genesis Garcia Mendoza': 386,
            'Georgia Department of Natural Resources': 388,
            'Gerlinger Steel & Supply': 389,
            'German Business for the Western United States (GACC West)': 1793,
            'Gevo': 1794,
            'GFP Ethanol, LLC': 1830,
            'Gibson Crane': 390,
            'Giotto\'s Alarm Tech Inc': 391,
            'GJ TeVelde Ranch Energy': 1831,
            'GJ Verti-Line Pumps, Inc': 1547,
            'GKN Hydrogen': 1832,
            'Gladstein, Neandross & Associates': 392,
            'Global Flex Mfg.': 1833,
            'Global Flex Mfg.': 393,
            'Global Industrial': 394,
            'Global Industrial': 1265,
            'Global Welding Services (GWS)': 1552,
            'Go Natural Gas': 1795,
            'Godinho Chopping, Inc.': 395,
            'Golden Empire Transit': 1796,
            'Golden State Farm Credit': 396,
            'Goldsmith Construction': 1797,
            'Gomez Mobile Notary': 397,
            'Goose Works, LLC': 1798,
            'Gospel Partners Media': 399,
            'Government Fleet Expo': 400,
            'Governor Control Systems, Inc.': 401,
            'GPL Odorizers': 1799,
            'Grace Church of the Valley': 402,
            'Grainger': 403,
            'Grating Pacific Inc': 1553,
            'Graybar': 1216,
            'GrayMac Storage': 1554,
            'Great Lakes Cheese': 1800,
            'Great Plains Dairy Services, Inc': 404,
            'Green Box Rentals Inc.': 405,
            'Green County': 1801,
            'Green County Register of Deeds': 406,
            'Greengasco, LLC': 407,
            'Grey Bar': 1557,
            'Grey Fox Consulting (PTY) LTD': 408,
            'GT Environmental Finance, LLC': 409,
            'GTech Global': 1802,
            'GTI Energy': 1202,
            'GTS Technical': 1558,
            'Guild Associates, Inc.': 410,
            'Gully Diesel Repair': 411,
            'Gully Equipment Repair & Sales': 412,
            'Gutierrez Spreading': 1290,
            'Hach Company': 413,
            'Hammink Dairy Consulting & Development': 1803,
            'Hampel Oil': 1804,
            'Hands That Touch': 414,
            'Hanford Renewable Energy, LLC': 1805,
            'Hannah B\'s Traveling Notary Service': 415,
            'Hansen Industries, Inc.': 416,
            'Harbor Freight': 1559,
            'Harcros Chemicals, Inc.': 1806,
            'Hardesty Exavating, Inc': 1560,
            'Harmony Grove Dairy Farm LLC': 417,
            'Harper Tile': 1839,
            'Harrell & Jackson': 1354,
            'Harrington Industrial Plastics': 418,
            'Harry Omensetter': 419,
            'Hart Energy Mapping & Data Services, LLC': 420,
            'Hartman Engineering': 1269,
            'Heatshield Products': 422,
            'Herd Co Cattle Co': 1807,
            'Hero Flare': 1808,
            'Herr Pedersen & Berglund LLP': 423,
            'HERR PEDERSEN & BERGLUND, LLP': 1809,
            'Hertz Rent-A-Car': 424,
            'Herum Crabtree Suntag Attorneys': 1810,
            'Hettinga Transportation, Inc.': 425,
            'High Country Fusion': 1561,
            'High Country Welding and Mechanic Services, LLC': 1234,
            'High Point Geosynthetic Service': 1185,
            'Highlands Energy, LLC': 1811,
            'Hilarides Dairy': 426,
            'Hiller Fire': 1812,
            'Hippo Hopper': 427,
            'HireRight, LLC': 428,
            'HMI Industrial Contractors': 1813,
            'Hobre Analyzer Solutions': 1814,
            'Holland & Knight': 1288,
            'HOLT of California': 1562,
            'Home Depot': 1563,
            'Homen Dairy Biogas LLC': 429,
            'Honeywell': 1815,
            'Hoogendam Dairy Biogas LLC': 430,
            'Houston Engineering Inc.': 1816,
            'Howdy Disposal': 431,
            'Howdy Enterprise': 1312,
            'HTH Companies, Inc.': 1817,
            'HTH Companies, Inc.': 1244,
            'HUB International Mountair': 1564,
            'HUG Engineering Inc': 432,
            'Huisman Mobile Blasting': 433,
            'Hunt & Sons, Inc': 434,
            'Hydrex': 1270,
            'Hydrite Chemical Co.': 435,
            'HydroFlo Tech': 1565,
            'Hydron Energy Inc.': 1818,
            'Ian Savage Sterk': 436,
            'Ice Qube': 1819,
            'Ice Qube': 437,
            'Icon Holsteins, LLC': 1820,
            'Idaho Department of Environmental Quality': 438,
            'Idaho Materials & Construction': 1567,
            'Idaho Power': 1568,
            'IFM Efector Inc.': 439,
            'Ilanco Environmental, LLC': 1821,
            'Immanuel Schools': 440,
            'InCorp Services, Inc.': 441,
            'Independence Environmental Services, LLC': 442,
            'Inductive Automation': 443,
            'Inductive Automation': 1822,
            'Industrial & Environmental Concepts, Inc.': 1823,
            'Industrial & Environmental Concepts, Inc.': 1377,
            'Industrial Air Centers': 444,
            'Industrial Automation Co': 445,
            'Industrial Electrical Company': 1569,
            'Industrial Networking Solutions': 446,
            'Industrial Pipe Solutions': 1370,
            'Industrial Repair Service INC.': 448,
            'Industrial Repair Service INC.': 1824,
            'Industrial Service Solutions': 1157,
            'Industrial Technologies and Services LLC': 1841,
            'Industrial Tests, Inc.': 449,
            'Industrial Welding': 450,
            'Industry Services Co., Inc.': 1825,
            'Industry Services Co., Inc.': 1413,
            'Infrared Industries, Inc.': 451,
            'InnoTech': 452,
            'Innovative AG Services': 453,
            'Innovative Control Solutions (ICS)': 1189,
            'Instrumart': 454,
            'InsulTech LLC': 455,
            'InsulTech, LLC': 1571,
            'INTERCO-3Machado Dairy Biogas': 1047,
            'INTERCO-Blue Sky Dairy Biogas': 1049,
            'INTERCO-Brand West Biogas': 1050,
            'INTERCO-Brasil Dairy Biogas': 1129,
            'INTERCO-Brooksco Biogas': 1051,
            'INTERCO-Butler County Biogas': 1053,
            'INTERCO-Central Texas Biogas': 1058,
            'INTERCO-Coelho Dairy Biogas': 1059,
            'INTERCO-Compliance Works': 1060,
            'INTERCO-Couco Creek Biogas': 1061,
            'INTERCO-Countryside Dairy Biogas': 1062,
            'INTERCO-Cow Power': 1063,
            'INTERCO-Daisy Lane Dairy Biogas': 1064,
            'INTERCO-Dakota Line Energy': 1065,
            'INTERCO-De Boer': 1067,
            'INTERCO-Denair Biogas': 1048,
            'INTERCO-Diamond J Dairy Biogas': 1070,
            'INTERCO-DJ South Dairy Biogas': 1069,
            'INTERCO-Double DJ Dairy Biogas': 1071,
            'INTERCO-Double Dutch Biogas': 1054,
            'INTERCO-Double L Dairy Biogas': 1072,
            'INTERCO-EI Aviation': 1073,
            'INTERCO-Fern Oaks': 1068,
            'INTERCO-Firefly Bio Energy': 1074,
            'INTERCO-Five H Dairy Biogas': 1075,
            'INTERCO-Five Points Pipeline': 1076,
            'INTERCO-Five Stones Holdings': 1077,
            'INTERCO-Gas Works': 1078,
            'INTERCO-Goose Works': 1079,
            'INTERCO-Homen Dairy Biogas': 1080,
            'INTERCO-Hoogendam Dairy Biogas': 1081,
            'INTERCO-JDS Dairy Biogas': 1084,
            'INTERCO-Jeffco Biogas': 1085,
            'INTERCO-John Galt Biogas': 1086,
            'INTERCO-Lakeside Pipeline': 1101,
            'INTERCO-Lakeside West Biogas': 1102,
            'INTERCO-Livestock Renewables': 1103,
            'INTERCO-Maas Energy Holdings': 1089,
            'INTERCO-Maas Energy Works': 1090,
            'INTERCO-Martins Farms Dairy Biogas': 1091,
            'INTERCO-Matos Dairy Biogas': 1092,
            'INTERCO-Matrix Properties': 1093,
            'INTERCO-Meirinho Dairy Biogas': 1094,
            'INTERCO-Meirinho West Dairy Biogas': 1095,
            'INTERCO-Melo Dairy Biogas': 1096,
            'INTERCO-Merced Pipeline': 1097,
            'INTERCO-Merced West Pipeline': 1098,
            'INTERCO-MEW Clean Energy Holdings': 1100,
            'INTERCO-MSS Operating': 1099,
            'INTERCO-NCE Bartlett': 1104,
            'INTERCO-NCE Wolbach': 1105,
            'INTERCO-Nebraska Clean Energy': 1106,
            'INTERCO-New Castle Biogas': 1107,
            'INTERCO-Pinnacle Biogas': 1055,
            'INTERCO-Poplar Lane Dairy Biogas': 1108,
            'INTERCO-RAM Energy Works': 1109,
            'INTERCO-Red Rock Dairy': 1110,
            'INTERCO-Rock Bottom Biogas': 1111,
            'INTERCO-Rock Prairie Biogas': 1056,
            'INTERCO-Rockshar Dairy Biogas': 1112,
            'INTERCO-Route 86 Biogas': 1113,
            'INTERCO-Route 86 Biogas - Grand View LLC': 1114,
            'INTERCO-Route 86 Biogas - High Plains LLC': 1115,
            'INTERCO-San Joaquin Valley Energy': 1057,
            'INTERCO-Second Street Energy LLC': 1130,
            'INTERCO-Skyline Biogas': 1116,
            'INTERCO-Southbrook Biogas': 1118,
            'INTERCO-Southeast Dairy Biogas': 1117,
            'INTERCO-Southwest Biogas': 1119,
            'INTERCO-Stateline Biogas': 1122,
            'INTERCO-Stotz': 1120,
            'INTERCO-T&C Louters Dairy Biogas': 1123,
            'INTERCO-Tipton Pipeline': 1066,
            'INTERCO-Triple G': 1121,
            'INTERCO-Troost Dairy Biogas': 1082,
            'INTERCO-Tuls Renewable Energy': 1052,
            'INTERCO-Van der Hoek Dairy Biogas': 1124,
            'INTERCO-Van Steyn': 1087,
            'INTERCO-Van Warmerdam': 1088,
            'INTERCO-Vista Verde Dairy Biogas': 1125,
            'INTERCO-Westbrook Biogas': 1126,
            'INTERCO-Wilson Dairy Biogas': 1083,
            'INTERCO-Wood River Biogas': 1127,
            'INTERCO-Zilker Mountain': 1128,
            'Internal Revenue Service': 456,
            'International Agri-Center, Inc.': 457,
            'Interra Global Corp': 1198,
            'Interspector Tools': 459,
            'Interwest Insurance Services, LLC': 460,
            'INTL FCStone': 1826,
            'Intrax': 461,
            'IPFS Corporation': 462,
            'Iron County Building Department': 1573,
            'Irrigation Design & Construction, LLC': 1153,
            'Isaac Callison': 463,
            'ISCO Industries, Inc': 1574,
            'Isotherm, Inc.': 1827,
            'ISP Supplies': 1828,
            'iTAG': 464,
            'Ivys Adsorption, Inc.': 465,
            'Ivys Energy Solutions': 1829,
            'J N R Construction': 466,
            'J Troost Dairy LP': 467,
            'J&D Wilson & Sons Dairy': 468,
            'J-W Power Company': 485,
            'J.P Morgan Chase Equipment Finance': 469,
            'Jack Griggs Inc': 470,
            'Jack Griggs, Inc': 1400,
            'Jack Van Warmerdam': 1017,
            'Jack\'s Git N Go': 1575,
            'Jacob and Nicole De Jong': 1018,
            'Jameson Hydro Crane Service': 1576,
            'Japheth Mast Photo': 471,
            'Jason Conrad Glass': 472,
            'Jason Stogner': 1019,
            'JC Lansdowne, Inc.': 473,
            'JCC Pumping, LLC': 1577,
            'JCRK, Inc': 1428,
            'JDS Ranch': 474,
            'Jefferson Coutny Recorder': 1135,
            'Jeffrey Burr, LTD.': 475,
            'Jeffrey Sharrits': 1020,
            'Jenkins Electric LLC': 476,
            'Jergen\'s Inc': 477,
            'Jetcut Manufacturing': 1175,
            'JG Electric': 478,
            'JGM III, Inc': 1399,
            'JGMIII, INC. Dairy Design Engineers': 479,
            'Jim Brisco Enterprises Inc': 480,
            'Joe Gomes & Sons': 481,
            'Jogler': 1365,
            'John De Jong Dairy, Inc.': 482,
            'John L Fragoso Jr Revocable Living Trust': 483,
            'Jonny Pratt': 1021,
            'Jose Cardenas Jr': 1022,
            'Joseph Pickens': 1023,
            'Joshua Krohn': 1024,
            'JPM Acoustics': 484,
            'JR Simplot Company': 486,
            'JT2 Inc': 487,
            'JT2, Inc.': 1578,
            'Juda Ag': 488,
            'Juda Ag, LLC': 1579,
            'Juda Ag, LLC': 1834,
            'Juda Ag, LLC': 1835,
            'Juda Ag, LLC': 1836,
            'Juda Ag, LLC': 1837,
            'Juda Ag, LLC': 1838,
            'Juda Ag, LLC': 1839,
            'Juda Ag, LLC': 1840,
            'Juda Ag, LLC': 1841,
            'Juda Ag, LLC': 1842,
            'Juda Ag, LLC': 1843,
            'Juda Ag, LLC': 1844,
            'Juda Ag, LLC': 1845,
            'Juda Ag, LLC': 1846,
            'Juda Ag, LLC': 1847,
            'Juda Ag, LLC': 1848,
            'Juda Ag, LLC': 1849,
            'Juda Ag, LLC': 1850,
            'Juda Ag, LLC': 1851,
            'Juda Ag, LLC': 1852,
            'Juda Ag, LLC': 1853,
            'Juda Ag, LLC': 1854,
            'Juda Ag, LLC': 1855,
            'Juda Ag, LLC': 1856,
            'Juda Ag, LLC': 1857,
            'Juda Ag, LLC': 1858,
            'Juda Ag, LLC': 1859,
            'Juda Ag, LLC': 1860,
            'Juda Ag, LLC': 1861,
            'Juda Ag, LLC': 1862,
            'Juda Ag, LLC': 1863,
            'Juda Ag, LLC': 1864,
            'Juda Ag, LLC': 1865,
            'Juda Ag, LLC': 1866,
            'Juda Ag, LLC': 1867,
            'Juda Ag, LLC': 1868,
            'Juda Ag, LLC': 1869,
            'Juda Ag, LLC': 1870,
            'Juda Ag, LLC': 1871,
            'Juda Ag, LLC': 1872,
            'Juda Ag, LLC': 1873,
            'Juda Ag, LLC': 1874,
            'Juda Ag, LLC': 1875,
            'Juda Ag, LLC': 1876,
            'Juda Ag, LLC': 1877,
            'Juda Ag, LLC': 1878,
            'Juda Ag, LLC': 1879,
            'Juda Ag, LLC': 1880,
            'Juda Ag, LLC': 1881,
            'Juda Ag, LLC': 1882,
            'Juda Ag, LLC': 1883,
            'Juda Ag, LLC': 1884,
            'Juda Ag, LLC': 1885,
            'Juda Ag, LLC': 1886,
            'Juda Ag, LLC': 1887,
            'Juda Ag, LLC': 1888,
            'Juda Ag, LLC': 1889,
            'Juda Ag, LLC': 1890,
            'Juda Ag, LLC': 1891,
            'Juda Ag, LLC': 1892,
            'Juda Ag, LLC': 1893,
            'Juda Ag, LLC': 1894,
            'Juda Ag, LLC': 1895,
            'Juda Ag, LLC': 1896,
            'Juda Ag, LLC': 1897,
            'Juda Ag, LLC': 1898,
            'Juda Ag, LLC': 1899,
            'Juda Ag, LLC': 1900,
            'Juda Ag, LLC': 1901,
            'Juda Ag, LLC': 1902,
            'Juda Ag, LLC': 1903,
            'Juda Ag, LLC': 1904,
            'Juda Ag, LLC': 1905,
            'Juda Ag, LLC': 1906,
            'Juda Ag, LLC': 1907,
            'Juda Ag, LLC': 1908,
            'Juda Ag, LLC': 1909,
            'Juda Ag, LLC': 1910,
            'Juda Ag, LLC': 1911,
            'Juda Ag, LLC': 1912,
            'Juda Ag, LLC': 1913,
            'Juda Ag, LLC': 1914,
            'Juda Ag, LLC': 1915,
            'Juda Ag, LLC': 1916,
            'Juda Ag, LLC': 1917,
            'Juda Ag, LLC': 1918,
            'Juda Ag, LLC': 1919,
            'Juda Ag, LLC': 1920,
            'Juda Ag, LLC': 1921,
            'Juda Ag, LLC': 1922,
            'Juda Ag, LLC': 1923,
            'Juda Ag, LLC': 1924,
            'Juda Ag, LLC': 1925,
            'Juda Ag, LLC': 1926,
            'Juda Ag, LLC': 1927,
            'Juda Ag, LLC': 1928,
            'Juda Ag, LLC': 1929,
            'Juda Ag, LLC': 1930,
            'Juda Ag, LLC': 1931,
            'Juda Ag, LLC': 1932,
            'Juda Ag, LLC': 1933,
            'Juda Ag, LLC': 1934,
            'Juda Ag, LLC': 1935,
            'Juda Ag, LLC': 1936,
            'Juda Ag, LLC': 1937,
            'Juda Ag, LLC': 1938,
            'Juda Ag, LLC': 1939,
            'Juda Ag, LLC': 1940,
            'Juda Ag, LLC': 1941,
            'Juda Ag, LLC': 1942,
            'Juda Ag, LLC': 1943,
            'Juda Ag, LLC': 1944,
            'Juda Ag, LLC': 1945,
            'Juda Ag, LLC': 1946,
            'Juda Ag, LLC': 1947,
            'Juda Ag, LLC': 1948,
            'Juda Ag, LLC': 1949,
            'Juda Ag, LLC': 1950,
            'Juda Ag, LLC': 1951,
            'Juda Ag, LLC': 1952,
            'Juda Ag, LLC': 1953,
            'Juda Ag, LLC': 1954,
            'Juda Ag, LLC': 1955,
            'Juda Ag, LLC': 1956,
            'Juda Ag, LLC': 1957,
            'Juda Ag, LLC': 1958,
            'Juda Ag, LLC': 1959,
            'Juda Ag, LLC': 1960,
            'Juda Ag, LLC': 1961,
            'Juda Ag, LLC': 1962,
            'Juda Ag, LLC': 1963,
            'Juda Ag, LLC': 1964,
            'Juda Ag, LLC': 1965,
            'Juda Ag, LLC': 1966,
            'Juda Ag, LLC': 1967,
            'Juda Ag, LLC': 1968,
            'Juda Ag, LLC': 1969,
            'Juda Ag, LLC': 1970,
            'Juda Ag, LLC': 1971,
            'Juda Ag, LLC': 1972,
            'Juda Ag, LLC': 1973,
            'Juda Ag, LLC': 1974,
            'Juda Ag, LLC': 1975,
            'Juda Ag, LLC': 1976,
            'Juda Ag, LLC': 1977,
            'Juda Ag, LLC': 1978,
            'Juda Ag, LLC': 1979,
            'Juda Ag, LLC': 1980,
            'Juda Ag, LLC': 1981,
            'Juda Ag, LLC': 1982,
            'Juda Ag, LLC': 1983,
            'Juda Ag, LLC': 1984,
            'Juda Ag, LLC': 1985,
            'Juda Ag, LLC': 1986,
            'Juda Ag, LLC': 1987,
            'Juda Ag, LLC': 1988,
            'Juda Ag, LLC': 1989,
            'Juda Ag, LLC': 1990,
            'Juda Ag, LLC': 1991,
            'Juda Ag, LLC': 1992,
            'Juda Ag, LLC': 1993,
            'Juda Ag, LLC': 1994,
            'Juda Ag, LLC': 1995,
            'Juda Ag, LLC': 1996,
            'Juda Ag, LLC': 1997,
            'Juda Ag, LLC': 1998,
            'Juda Ag, LLC': 1999,
            'Juda Ag, LLC': 2000
        }

        # Add fuzzy matching for vendor names
        self.vendor_matcher = FuzzyMatcher(self.vendor_mapping.keys())

        # Mapping of abbreviated to full subsidiary names and their IDs
        self.subsidiary_mapping = {
            # Complete mapping from the image
            'Finley Bio Energy': ('Finley Bio Energy', 42),
            'Five Points Pipeline': ('Five Points Pipeline', 35),
            'Van der Hoek Dairy Biogas': ('Van der Hoek Dairy Biogas', 37),
            'Wilson Group': ('Wilson Group', 38),
            'Grand Plains Renewables': ('Grand Plains Renewables', 127),
            'Livestock Renewables': ('Livestock Renewables', 4),
            'Central Texas Biogas': ('Central Texas Biogas', 11),
            'Compliance Works': ('Compliance Works', 9),
            'Dairy Lane Dairy Biogas': ('Dairy Lane Dairy Biogas', 13),
            'Five Stones Holdings': ('Five Stones Holdings', 7),
            'Goose Works': ('Goose Works', 8),
            'M&S Operating': ('M&S Operating', 15),
            'New Castle Biogas': ('New Castle Biogas', 128),
            'Rock Bottom Biogas': ('Rock Bottom Biogas', 12),
            'Skyview Biogas': ('Skyview Biogas', 6),
            'Southwest Biogas': ('Southwest Biogas', 14),
            'Triple G': ('Triple G', 105),
            'Stateline Biogas': ('Stateline Biogas', 10),
            'Mass Energy Works': ('Mass Energy Works', 3),
            'Blue Sky Dairy Biogas': ('Blue Sky Dairy Biogas', 86),
            'East Side Biogas': ('East Side Biogas', 126),
            'Coucou Creek Biogas': ('Coucou Creek Biogas', 68),
            'Core Power': ('Core Power', 75),
            'El Aviation': ('El Aviation', 73),
            'Gas Works': ('Gas Works', 74),
            'JDD Dairy Biogas': ('JDD Dairy Biogas', 67),
            'Jon Galt Biogas': ('Jon Galt Biogas', 65),
            'Van Steyn': ('Van Steyn', 102),
            'Van Warmerdam': ('Van Warmerdam', 103),
            'Lakeside West Biogas': ('Lakeside West Biogas', 64),
            'Countryside Construction': ('Countryside Construction', 121),
            'Double L Dairy Biogas': ('Double L Dairy Biogas', 93),
            'Purple Lane Dairy Biogas': ('Purple Lane Dairy Biogas', 100),
            'Martiny Holdings': ('Martiny Holdings', 72),
            'Martins Farms Dairy Biogas': ('Martins Farms Dairy Biogas', 70),
            'Matrix Properties': ('Matrix Properties', 77),
            'Machado West Dairy Biogas': ('Machado West Dairy Biogas', 69),
            'Manned Pipeline': ('Manned Pipeline', 61),
            'DJ South Dairy Biogas': ('DJ South Dairy Biogas', 82),
            'Frank I Dairy Biogas': ('Frank I Dairy Biogas', 83),
            'Herman Dairy Biogas': ('Herman Dairy Biogas', 89),
            'Hopington Dairy Biogas': ('Hopington Dairy Biogas', 88),
            'Machado Dairy Biogas': ('Machado Dairy Biogas', 85),
            'Main Dairy Biogas': ('Main Dairy Biogas', 90),
            'Red Rock Dairy': ('Red Rock Dairy', 86),
            'Roadside Dairy Biogas': ('Roadside Dairy Biogas', 87),
            'Valley West Dairy Biogas': ('Valley West Dairy Biogas', 88),
            'Minerva West Pipeline': ('Minerva West Pipeline', 92),
            'Minertech Biogas': ('Minertech Biogas', 91),
            'Crafton Dairy Biogas': ('Crafton Dairy Biogas', 95),
            'Power Biogas': ('Power Biogas', 96),
            'Diamond J Dairy Biogas': ('Diamond J Dairy Biogas', 92),
            'Double D2 Dairy Biogas': ('Double D2 Dairy Biogas', 122),
            'Matos Dairy Biogas': ('Matos Dairy Biogas', 123),
            'FKC Leilana Dairy Biogas': ('FKC Leilana Dairy Biogas', 93),
            'Troost Dairy Biogas': ('Troost Dairy Biogas', 94),
            'RAM Energy Works': ('RAM Energy Works', 71),
            'San Joaquin Valley Energy': ('San Joaquin Valley Energy', 125),
            'Tara Energy': ('Tara Energy', 63),
            'De Beer': ('De Beer', 97),
            'Fern Oaks': ('Fern Oaks', 98),
            'Lakeside Pipeline': ('Lakeside Pipeline', 34),
            'MEW Clean Energy Holdings': ('MEW Clean Energy Holdings', 36),
            'Grand West Biogas': ('Grand West Biogas', 45),
            'Dakota Line Energy': ('Dakota Line Energy', 46),
            'Southwest Biogas': ('Southwest Biogas', 48),
            'Brookside Biogas': ('Brookside Biogas', 49),
            'JeffCo Biogas': ('JeffCo Biogas', 50),
            'Southbrook Biogas': ('Southbrook Biogas', 51),
            'Westbrook Biogas': ('Westbrook Biogas', 52),
            'Wood River Biogas': ('Wood River Biogas', 47),
            'Nebraska Clean Energy': ('Nebraska Clean Energy', 43),
            'NCE Bartlett': ('NCE Bartlett', 57),
            'NCE Wolbach': ('NCE Wolbach', 58),
            'Route 95 Biogas': ('Route 95 Biogas', 44),
            'Grand View': ('Grand View', 59),
            'High Plains': ('High Plains', 60),
            'Second Street Energy': ('Second Street Energy', 124),
            'TLR Renewable Energy': ('TLR Renewable Energy', 41),
            'Butler County Biogas': ('Butler County Biogas', 53),
            'Double D Dairy Biogas': ('Double D Dairy Biogas', 54),
            'Pinnacle Biogas': ('Pinnacle Biogas', 55),
            'Rock Peak Biogas': ('Rock Peak Biogas', 56),
            'Zilker Mountain': ('Zilker Mountain', 119),
            # Special mappings based on your examples
            '3MD': ('3Machado Dairy Biogas', 85),
            'DDJ': ('Double DJ Dairy Biogas', 67),
            'JDS': ('JDS Dairy Biogas', 67),
            'FPPS': ('Five Points Pipeline', 35),
            'FPH': ('Five Points Pipeline', 35),
            'COU': ('Coucou Creek Biogas', 68)
        }

        # Known invoice number to subsidiary mappings for training
        self.known_mappings = {
            '97949': ('JDS Dairy Biogas', 67),
            '1316': ('JDS Dairy Biogas', 67),
            '2049-3': ('Five Points Pipeline', 35),
            'C372675': ('Five Points Pipeline', 35),
            '167306147-0001': ('Double DJ Dairy Biogas', 67),
            '328791': ('Coucou Creek Biogas', 68),
            '6004': ('3Machado Dairy Biogas', 85),
            '23379': ('3Machado Dairy Biogas', 85),
            '042501': ('3Machado Dairy Biogas', 85)
        }

        # Common payment terms standardization
        self.terms_mapping = {
            'net30': 'Net 30',
            'net 30': 'Net 30',
            'net60': 'Net 60',
            'net 60': 'Net 60',
            'due on receipt': 'Due on Receipt',
            'due upon receipt': 'Due on Receipt',
            'cod': 'COD',
            'cash on delivery': 'COD'
        }

        # Add text extraction cache
        self._text_cache = {}

    def _extract_page_text(self, page):
        """Extract text from a single page"""
        try:
            text = page.extract_text() or ""
            if not text.strip():
                # Convert page to image
                pix = page.to_image()
                img = pix.original
                # Perform OCR
                text = pytesseract.image_to_string(img)
            return text
        except Exception as e:
            logger.error(f"Error extracting text from page: {str(e)}")
            return ""

    def extract_text_from_pdf(self, pdf_path):
        """Optimized text extraction with caching and parallel processing"""
        # Check cache first
        if pdf_path in self._text_cache:
            return self._text_cache[pdf_path]
            
        try:
            with pdfplumber.open(pdf_path) as pdf:
                # Process pages in parallel
                with concurrent.futures.ThreadPoolExecutor() as executor:
                    texts = list(executor.map(self._extract_page_text, pdf.pages))
                
                # Combine texts with proper spacing
                text = "\n\n".join(filter(None, texts))
                
                # Cache the result
                self._text_cache[pdf_path] = text
                return text
        except Exception as e:
            logger.error(f"Error extracting text from PDF {pdf_path}: {str(e)}")
            return ""

    @lru_cache(maxsize=100)
    def extract_vendor_info(self, text):
        """Optimized vendor extraction with caching - excludes description/table areas"""
        # First, identify and exclude description/table areas to prevent false matches
        lines = text.split('\n')
        vendor_search_lines = []
        
        # Patterns that indicate description/table content (same as in extract_memo)
        description_patterns = [
            r'(?i)description\s*of\s*(?:work|services?)',
            r'(?i)scope\s*of\s*(?:work|services?)',
            r'(?i)(?:work|service)\s*performed',
            r'(?i)project\s*description',
            r'(?i)item\s*description'
        ]
        
        # Table header patterns (same as in extract_memo)
        table_start_patterns = [
            r'(?i)^\s*(?:item|description|service)',
            r'(?i)^\s*(?:qty|quantity)\s+(?:description|item)',
            r'(?i)^\s*(?:line\s+item)',
            r'(?i)^\s*(?:qty|quantity|rate|amount|price|total)'
        ]
        
        # Patterns that indicate proper vendor information areas
        vendor_section_patterns = [
            r'(?i)(?:vendor|from|remit\s+to|bill\s+from)',
            r'(?i)(?:company|business|corp|inc|llc)',
            r'(?i)(?:invoice|statement|bill)',
            r'(?i)(?:address|contact|phone|email)'
        ]
        
        in_table_section = False
        table_section_depth = 0
        
        for i, line in enumerate(lines):
            line_stripped = line.strip()
            if not line_stripped:
                continue
                
            # Check if we're entering a table/description section
            is_table_header = any(re.match(pattern, line) for pattern in table_start_patterns)
            is_description_section = any(re.search(pattern, line) for pattern in description_patterns)
            
            if is_table_header or is_description_section:
                in_table_section = True
                table_section_depth = 0
                continue
            
            # If we're in a table section, track depth and skip content lines
            if in_table_section:
                # Check if this looks like table content (has numbers, prices, etc.)
                has_table_content = (
                    re.search(r'\$[\d,]+\.?\d*', line_stripped) or  # Has prices
                    re.search(r'\b\d+\s*x\s*\d+', line_stripped) or  # Has quantities like "1 x 2"
                    re.search(r'\bqty\b|\brate\b|\btotal\b', line_stripped, re.IGNORECASE) or  # Has table terms
                    (len(re.findall(r'\d+', line_stripped)) >= 2 and len(line_stripped) > 20)  # Multiple numbers in a long line
                )
                
                if has_table_content:
                    table_section_depth += 1
                    continue
                elif table_section_depth > 0:
                    # We might still be in the table if we have fewer than 3 non-table lines
                    if table_section_depth < 3:
                        continue
                    else:
                        in_table_section = False
                        table_section_depth = 0
            
            # Skip lines that are clearly part of descriptions/services
            skip_patterns = [
                r'(?i)description|service|work\s+performed|project|scope',
                r'(?i)qty|quantity|rate|amount|price|subtotal|total',
                r'(?i)item\s+\d+|line\s+\d+',
                r'^\s*\d+\s+.*\$',  # Lines starting with numbers and ending with prices
                r'(?i)materials?|labor|equipment|supplies'
            ]
            
            if any(re.search(pattern, line_stripped) for pattern in skip_patterns):
                continue
            
            # Prioritize lines that are likely to contain vendor information
            has_vendor_indicators = any(re.search(pattern, line_stripped) for pattern in vendor_section_patterns)
            is_top_section = i < len(lines) * 0.3  # First 30% of document
            
            # Only include lines that are likely vendor information areas
            if (has_vendor_indicators or 
                is_top_section or 
                (i < 10 and len(line_stripped) > 10)):  # First 10 lines with substantial content
                vendor_search_lines.append(line_stripped)
        
        # Now search for vendor information only in the filtered lines
        vendor_search_text = '\n'.join(vendor_search_lines)
        text_lower = vendor_search_text.lower()
        
        # First try exact matches with common vendor patterns
        for vendor_name, vendor_id in self.vendor_mapping.items():
            vendor_lower = vendor_name.lower()
            if vendor_lower in text_lower:
                # Verify it's a proper match (not part of another word)
                pattern = fr'\b{re.escape(vendor_lower)}\b'
                if re.search(pattern, text_lower):
                    return vendor_name, vendor_id
                
        # Try fuzzy matching only on the filtered vendor-relevant lines
        chunks = [chunk.strip() for chunk in vendor_search_lines if len(chunk.strip()) > 3]
        
        with concurrent.futures.ThreadPoolExecutor() as executor:
            futures = [executor.submit(self.vendor_matcher.find_best_match, chunk) 
                      for chunk in chunks]
            
            best_match = None
            best_score = 0
            
            for future in concurrent.futures.as_completed(futures):
                match, score = future.result()
                if match and score > best_score:
                    best_match = match
                    best_score = score
                    
        if best_match:
            return best_match, self.vendor_mapping[best_match]
            
        return None, None

    def extract_invoice_number(self, text, pdf_path):
        """Extract invoice number using various patterns."""
        # First try to get invoice number from filename as it's often most reliable
        filename = os.path.basename(pdf_path)
        filename_patterns = [
            r'(?i)IN\s+([A-Z]?\d+[-\w]*)',  # Matches "IN 12345" or "IN C372675"
            r'(?i)INV\s+([A-Z]?\d+[-\w]*)',  # Matches "INV 12345"
            r'(?i)[-_]\s*([A-Z]?\d+[-\w]*)\.pdf$',  # Numbers at end of filename
            r'(?i)(?:^|\s|-)([A-Z]\d+[-/]?\w*)(?:\s|$|\.pdf)',  # Prefixed numbers like C372675
        ]
        
        for pattern in filename_patterns:
            match = re.search(pattern, filename)
            if match:
                result = match.group(1).strip()
                if any(c.isdigit() for c in result):
                    return result

        # Then try patterns in the text content
        patterns = [
            r'(?i)invoice\s*#?\s*[:# ]*(\d+[-/]?\w*)',
            r'(?i)invoice\s*number\s*[:# ]*(\d+[-/]?\w*)',
            r'(?i)inv\s*#?\s*[:# ]*(\d+[-/]?\w*)',
            r'(?i)invoice:\s*[:# ]*(\d+[-/]?\w*)',
            r'(?i)IN\s+(\d+[-/]?\w*)',
            # Add patterns for invoice numbers with prefixes
            r'(?i)invoice\s*(?:no\.|number|#)?\s*[:# ]*((?:[A-Z]{1,3})?\d+[-/]?\w*)',
            r'(?i)(?:no\.|number|#)\s*[:# ]*((?:[A-Z]{1,3})?\d+[-/]?\w*)',
            # Add pattern for invoice numbers with C prefix (like C372675)
            r'(?i)(?:^|\s)([A-Z]\d+[-/]?\w*)(?:\s|$)',
        ]
        
        for pattern in patterns:
            match = re.search(pattern, text)
            if match:
                result = match.group(1).strip()
                # Validate the result - should contain at least one number
                if any(c.isdigit() for c in result):
                    return result
        
        # If still not found, try to find any number-like pattern in the filename
        number_match = re.search(r'(?i)(?:^|\s|-)([A-Z]?\d+(?:[-/]\w+)?)(?:\s|$|\.pdf)', filename)
        if number_match:
            return number_match.group(1).strip()
            
        return None

    def extract_date(self, text):
        """Extract date using various patterns."""
        patterns = [
            r'(?i)invoice\s*date[:\s]*([\d]{1,2}[-/][\d]{1,2}[-/][\d]{2,4})',
            r'(?i)date[:\s]*([\d]{1,2}[-/][\d]{1,2}[-/][\d]{2,4})',
            r'(?i)([\d]{1,2}[-/][\d]{1,2}[-/][\d]{2,4})'
        ]
        
        current_year = datetime.now().year
        
        for pattern in patterns:
            match = re.search(pattern, text)
            if match:
                try:
                    date = parser.parse(match.group(1))
                    if date.year > current_year:
                        date = date.replace(year=current_year)
                    return date
                except ValueError:
                    continue
        return None

    def extract_terms(self, text):
        """Extract payment terms."""
        patterns = [
            r'(?i)payment\s+terms:?\s*([^\n]+)',
            r'(?i)terms:?\s*([^\n]+)',
            r'(?i)net\s+(\d+)\s*days?',
            r'(?i)due\s+in\s+(\d+)\s*days?',
            r'(?i)due\s+on\s+receipt',
            r'(?i)due\s+upon\s+receipt'
        ]
        
        for pattern in patterns:
            match = re.search(pattern, text)
            if match:
                if 'receipt' in pattern.lower():
                    return 'Due on Receipt'
                
                terms = match.group(1).strip() if match.groups() else match.group(0)
                terms = terms.lower()
                
                # Check for "Net X" terms
                net_match = re.search(r'net\s*(\d+)', terms)
                if net_match:
                    days = net_match.group(1)
                    return f"Net {days}"
                
                # Check mapped terms
                for key, value in self.terms_mapping.items():
                    if key in terms:
                        return value
                
                # Default to Net 30 if no clear terms found
                return 'Net 30'
        return 'Net 30'  # Default terms

    def extract_memo(self, text):
        """Extract memo/description from invoice."""
        # First try to find a description section
        description_patterns = [
            r'(?i)description\s*of\s*(?:work|services?):?\s*([^\n]+?)(?=\s*(?:qty|quantity|rate|amount|price|\$|total|\n|$))',
            r'(?i)scope\s*of\s*(?:work|services?):?\s*([^\n]+?)(?=\s*(?:qty|quantity|rate|amount|price|\$|total|\n|$))',
            r'(?i)(?:work|service)\s*performed:?\s*([^\n]+?)(?=\s*(?:qty|quantity|rate|amount|price|\$|total|\n|$))',
            r'(?i)project\s*description:?\s*([^\n]+?)(?=\s*(?:qty|quantity|rate|amount|price|\$|total|\n|$))',
            r'(?i)item\s*description:?\s*([^\n]+?)(?=\s*(?:qty|quantity|rate|amount|price|\$|total|\n|$))'
        ]
        
        # Try description patterns first
        for pattern in description_patterns:
            match = re.search(pattern, text, re.IGNORECASE | re.MULTILINE)
            if match:
                memo = match.group(1).strip()
                if self._is_valid_memo(memo):
                    return memo

        # Try to find items in a table structure
        lines = text.split('\n')
        table_start_patterns = [
            r'(?i)^\s*(?:item|description|service)',
            r'(?i)^\s*(?:qty|quantity)\s+(?:description|item)',
            r'(?i)^\s*(?:line\s+item)'
        ]
        
        for i, line in enumerate(lines):
            if any(re.match(pattern, line) for pattern in table_start_patterns):
                # Look at the next line for the actual description
                if i + 1 < len(lines):
                    potential_memo = lines[i + 1].strip()
                    if self._is_valid_memo(potential_memo):
                        return potential_memo

        # Look for lines that appear to be descriptions
        for line in lines:
            line = line.strip()
            # Skip lines that are likely headers or totals
            if not any(keyword in line.lower() for keyword in [
                'invoice', 'total', 'subtotal', 'balance', 'payment',
                'bill to', 'ship to', 'date', 'terms', 'due date'
            ]):
                # Check if line contains both text and numbers (common in item descriptions)
                if (len(line) > 15 and 
                    any(c.isalpha() for c in line) and 
                    not line.startswith('$') and
                    not re.match(r'^\d+[\s\-]', line)):
                    if self._is_valid_memo(line):
                        return line
        
        return None

    def _is_valid_memo(self, memo):
        """Helper method to validate memo content."""
        if not memo or len(memo) < 10:
            return False
            
        # Clean up memo
        memo = re.sub(r'\s+', ' ', memo)
        
        # Remove common table headers and amounts
        memo = re.sub(r'(?i)(qty|quantity|rate|amount|price|\$|total|description|item)', '', memo)
        memo = memo.strip()
        
        # Check if memo contains actual content
        if (len(memo) < 10 or 
            memo.isspace() or 
            memo.isdigit() or 
            all(c.isdigit() or c.isspace() or c in '.,/-$%' for c in memo)):
            return False
            
        # Check for common invalid memos
        invalid_patterns = [
            r'^\d+$',  # Just numbers
            r'^\$[\d,.]+$',  # Just an amount
            r'^page\s+\d+$',  # Page numbers
            r'^\d{1,2}/\d{1,2}/\d{2,4}$'  # Dates
        ]
        
        if any(re.match(pattern, memo, re.IGNORECASE) for pattern in invalid_patterns):
            return False
            
        return True

    def extract_amount(self, text):
        """Extract total amount using various patterns."""
        def parse_amount(amount_str):
            """Helper to parse amount string to float."""
            try:
                # Remove any currency symbols and commas
                cleaned = re.sub(r'[\$£€,]', '', amount_str)
                return float(cleaned)
            except (ValueError, TypeError):
                return None

        def is_valid_amount(amount):
            """Helper to validate amount."""
            return amount is not None and 0.01 <= amount <= 10000000  # Increased range for larger amounts

        # Split into lines for better processing
        lines = text.split('\n')
        amounts = []  # List of (amount, confidence, line_number)

        # First look for explicit total amount patterns
        total_patterns = [
            # Most specific patterns first
            r'(?i)total\s+amount\s*(?:due)?[:\s]*[\$£€]?\s*([\d,]+\.?\d*)',
            r'(?i)invoice\s+total[:\s]*[\$£€]?\s*([\d,]+\.?\d*)',
            r'(?i)total\s+invoice[:\s]*[\$£€]?\s*([\d,]+\.?\d*)',
            r'(?i)grand\s+total[:\s]*[\$£€]?\s*([\d,]+\.?\d*)',
            r'(?i)balance\s+due[:\s]*[\$£€]?\s*([\d,]+\.?\d*)',
            r'(?i)amount\s+due[:\s]*[\$£€]?\s*([\d,]+\.?\d*)',
            # More general patterns
            r'(?i)total[:\s]*[\$£€]?\s*([\d,]+\.?\d*)',
            r'(?i)due[:\s]*[\$£€]?\s*([\d,]+\.?\d*)',
            r'[\$£€]\s*([\d,]+\.?\d*)\s*(?:total|due)',
            # Look for standalone amounts that might be totals
            r'(?:^|\s)[\$£€]\s*([\d,]+\.?\d*)(?:\s*$)',
        ]

        # Process each line
        for line_num, line in enumerate(lines):
            line = line.strip()
            
            # Skip lines that are clearly not totals
            if re.search(r'(?i)subtotal|tax|discount|shipping|unit|qty|quantity|rate|each', line):
                continue

            # Look for explicit total patterns
            for pattern in total_patterns:
                matches = list(re.finditer(pattern, line))
                if matches:
                    for match in matches:
                        amount = parse_amount(match.group(1))
                        if is_valid_amount(amount):
                            # Higher confidence if it's an explicit total
                            confidence = 4 if 'total' in pattern.lower() else 3
                            # Even higher if it's at the end of the document
                            if line_num > len(lines) * 0.8:  # In the last 20% of the document
                                confidence += 1
                            amounts.append((amount, confidence, line_num))

            # Look for currency amounts in the line
            currency_matches = re.finditer(r'[\$£€]\s*([\d,]+\.?\d*)', line)
            for match in currency_matches:
                amount = parse_amount(match.group(1))
                if is_valid_amount(amount):
                    # Base confidence for currency amounts
                    confidence = 1
                    # Higher confidence if it's near the end of the document
                    if line_num > len(lines) * 0.8:
                        confidence += 1
                    # Higher confidence if it's the only number on the line
                    if len(re.findall(r'\d+', line)) <= 2:  # Allow for the amount itself (2 parts)
                        confidence += 1
                    amounts.append((amount, confidence, line_num))

        if amounts:
            # Sort by confidence (highest first), line number (latest first), and amount (highest first)
            amounts.sort(key=lambda x: (-x[1], -x[2], -x[0]))
            
            # Log the top candidates for debugging
            logger.debug("Top amount candidates:")
            for amount, confidence, line_num in amounts[:3]:
                logger.debug(f"Amount: ${amount:,.2f}, Confidence: {confidence}, Line: {line_num}")
            
            # Return the highest confidence amount
            return "${:,.2f}".format(amounts[0][0])
            
        return None

    def _match_subsidiary(self, text, pdf_path, invoice_number):
        """Enhanced subsidiary matching using multiple strategies"""
        # Strategy 1: Check known invoice number mappings
        if invoice_number in self.known_mappings:
            return self.known_mappings[invoice_number]

        # Strategy 2: Check filename for subsidiary prefixes
        filename = os.path.basename(pdf_path).lower()
        common_prefixes = {
            # Original mappings
            '3md': ('3Machado Dairy Biogas', 85),
            'ddj': ('Double DJ Dairy Biogas', 67),
            'jds': ('JDS Dairy Biogas', 67),
            'fpps': ('Five Points Pipeline', 35),
            'fph': ('Five Points Pipeline', 35),
            'cou': ('Coucou Creek Biogas', 68),
            'md': ('3Machado Dairy Biogas', 85),
            'fp': ('Five Points Pipeline', 35),
            'jd': ('JDS Dairy Biogas', 67),
            'cc': ('Coucou Creek Biogas', 68),
            '3m': ('3Machado Dairy Biogas', 85),
            'double': ('Double DJ Dairy Biogas', 67),
            'five': ('Five Points Pipeline', 35),
            'coucou': ('Coucou Creek Biogas', 68),
            # Additional variations
            '3machado': ('3Machado Dairy Biogas', 85),
            'machado': ('3Machado Dairy Biogas', 85),
            'doublej': ('Double DJ Dairy Biogas', 67),
            'double-dj': ('Double DJ Dairy Biogas', 67),
            'double_dj': ('Double DJ Dairy Biogas', 67),
            'jdsdairy': ('JDS Dairy Biogas', 67),
            'jd-dairy': ('JDS Dairy Biogas', 67),
            'jd_dairy': ('JDS Dairy Biogas', 67),
            'fivepoints': ('Five Points Pipeline', 35),
            'five-points': ('Five Points Pipeline', 35),
            'five_points': ('Five Points Pipeline', 35),
            'coucou-creek': ('Coucou Creek Biogas', 68),
            'coucou_creek': ('Coucou Creek Biogas', 68),
            'creek': ('Coucou Creek Biogas', 68),
            # Common abbreviations
            '3md': ('3Machado Dairy Biogas', 85),
            'ddj': ('Double DJ Dairy Biogas', 67),
            'jds': ('JDS Dairy Biogas', 67),
            'fpp': ('Five Points Pipeline', 35),
            'ccb': ('Coucou Creek Biogas', 68),
            'md': ('3Machado Dairy Biogas', 85),
            'fp': ('Five Points Pipeline', 35),
            'jd': ('JDS Dairy Biogas', 67),
            'cc': ('Coucou Creek Biogas', 68)
        }
        
        # Check filename prefixes
        for prefix, subsidiary in common_prefixes.items():
            if filename.startswith(prefix):
                return subsidiary

        # Strategy 3: Look for subsidiary patterns in text
        text_lower = text.lower()
        
        # Common patterns that indicate subsidiary information
        subsidiary_patterns = [
            # Original patterns
            r'(?i)bill\s+to:?\s*([^\n]+)',
            r'(?i)customer:?\s*([^\n]+)',
            r'(?i)client:?\s*([^\n]+)',
            r'(?i)project:?\s*([^\n]+)',
            r'(?i)location:?\s*([^\n]+)',
            r'(?i)site:?\s*([^\n]+)',
            r'(?i)facility:?\s*([^\n]+)',
            r'(?i)subsidiary:?\s*([^\n]+)',
            r'(?i)company:?\s*([^\n]+)',
            # Additional patterns
            r'(?i)attention:?\s*([^\n]+)',
            r'(?i)attn:?\s*([^\n]+)',
            r'(?i)for:?\s*([^\n]+)',
            r'(?i)regarding:?\s*([^\n]+)',
            r'(?i)re:?\s*([^\n]+)',
            r'(?i)account:?\s*([^\n]+)',
            r'(?i)account\s+name:?\s*([^\n]+)',
            r'(?i)account\s+number:?\s*([^\n]+)',
            r'(?i)job\s+site:?\s*([^\n]+)',
            r'(?i)job\s+location:?\s*([^\n]+)',
            r'(?i)work\s+site:?\s*([^\n]+)',
            r'(?i)work\s+location:?\s*([^\n]+)',
            r'(?i)service\s+location:?\s*([^\n]+)',
            r'(?i)service\s+site:?\s*([^\n]+)',
            r'(?i)delivery\s+to:?\s*([^\n]+)',
            r'(?i)ship\s+to:?\s*([^\n]+)',
            r'(?i)shipping\s+address:?\s*([^\n]+)',
            r'(?i)billing\s+address:?\s*([^\n]+)',
            r'(?i)remit\s+to:?\s*([^\n]+)',
            r'(?i)payment\s+to:?\s*([^\n]+)',
            r'(?i)invoice\s+to:?\s*([^\n]+)',
            r'(?i)invoice\s+for:?\s*([^\n]+)',
            r'(?i)invoice\s+regarding:?\s*([^\n]+)',
            r'(?i)invoice\s+re:?\s*([^\n]+)',
            r'(?i)invoice\s+account:?\s*([^\n]+)',
            r'(?i)invoice\s+account\s+name:?\s*([^\n]+)',
            r'(?i)invoice\s+account\s+number:?\s*([^\n]+)',
            r'(?i)invoice\s+job\s+site:?\s*([^\n]+)',
            r'(?i)invoice\s+job\s+location:?\s*([^\n]+)',
            r'(?i)invoice\s+work\s+site:?\s*([^\n]+)',
            r'(?i)invoice\s+work\s+location:?\s*([^\n]+)',
            r'(?i)invoice\s+service\s+location:?\s*([^\n]+)',
            r'(?i)invoice\s+service\s+site:?\s*([^\n]+)',
            r'(?i)invoice\s+delivery\s+to:?\s*([^\n]+)',
            r'(?i)invoice\s+ship\s+to:?\s*([^\n]+)',
            r'(?i)invoice\s+shipping\s+address:?\s*([^\n]+)',
            r'(?i)invoice\s+billing\s+address:?\s*([^\n]+)',
            r'(?i)invoice\s+remit\s+to:?\s*([^\n]+)',
            r'(?i)invoice\s+payment\s+to:?\s*([^\n]+)'
        ]
        
        # Extract potential subsidiary information
        potential_subsidiary_text = []
        for pattern in subsidiary_patterns:
            matches = re.finditer(pattern, text_lower)
            for match in matches:
                potential_subsidiary_text.append(match.group(1).strip())
        
        # Add the first few lines of the document as they often contain subsidiary info
        first_lines = [line.strip() for line in text.split('\n')[:10] if line.strip()]  # Increased from 5 to 10
        potential_subsidiary_text.extend(first_lines)
        
        # Add lines containing common keywords
        keyword_lines = []
        keywords = ['subsidiary', 'company', 'customer', 'client', 'project', 'location', 'site', 'facility']
        for line in text.split('\n'):
            line_lower = line.lower()
            if any(keyword in line_lower for keyword in keywords):
                keyword_lines.append(line.strip())
        potential_subsidiary_text.extend(keyword_lines)
        
        # Strategy 4: Fuzzy matching with improved chunking
        subsidiary_names = list(self.subsidiary_mapping.keys())
        matcher = FuzzyMatcher(subsidiary_names)
        
        best_match = None
        best_score = 0
        
        # Try matching against potential subsidiary text first
        for text_chunk in potential_subsidiary_text:
            match, score = matcher.find_best_match(text_chunk, min_score=65)  # Lowered threshold
            if match and score > best_score:
                best_match = match
                best_score = score
        
        # If no good match found, try matching against the entire text in chunks
        if not best_match or best_score < 65:
            # Split text into meaningful chunks
            chunks = []
            current_chunk = []
            
            for line in text.split('\n'):
                line = line.strip()
                if not line:
                    if current_chunk:
                        chunks.append(' '.join(current_chunk))
                        current_chunk = []
                else:
                    current_chunk.append(line)
            
            if current_chunk:
                chunks.append(' '.join(current_chunk))
            
            # Try matching against each chunk
            for chunk in chunks:
                match, score = matcher.find_best_match(chunk, min_score=65)
                if match and score > best_score:
                    best_match = match
                    best_score = score
        
        # Strategy 5: Look for common abbreviations in text
        if not best_match or best_score < 65:
            for prefix, subsidiary in common_prefixes.items():
                if prefix in text_lower:
                    return subsidiary
        
        # Return the best match if confidence is high enough
        if best_match and best_score >= 65:
            return self.subsidiary_mapping[best_match]
        
        # Strategy 6: Look for INTERCO- prefixes in text
        interco_pattern = r'(?i)INTERCO-([A-Za-z\s]+)'
        interco_match = re.search(interco_pattern, text)
        if interco_match:
            interco_name = interco_match.group(1).strip()
            # Try to match the INTERCO name to a subsidiary
            match, score = matcher.find_best_match(interco_name, min_score=65)
            if match:
                return self.subsidiary_mapping[match]
        
        return None, None

    def process_invoice(self, pdf_path):
        """Enhanced invoice processing with vendor-specific templates"""
        logger.info(f"Processing invoice: {pdf_path}")
        
        # Extract text with caching
        text = self.extract_text_from_pdf(pdf_path)
        if not text:
            logger.error(f"No text could be extracted from {pdf_path}")
            return None
        
        # First, try to identify the vendor to use vendor-specific extraction
        vendor_name, vendor_id = self.extract_vendor_info(text)
        vendor_template_data = None
        
        if vendor_name:
            # Try vendor-specific extraction first
            vendor_template_data = self.vendor_training_system.extract_with_vendor_template(
                vendor_name, text, pdf_path
            )
            if vendor_template_data:
                logger.info(f"Using vendor-specific template for {vendor_name}")
        
        # Process all extractions (vendor-specific data will override general extraction where available)
        with concurrent.futures.ThreadPoolExecutor() as executor:
            # Start all extraction tasks
            invoice_number_future = executor.submit(self.extract_invoice_number, text, pdf_path)
            date_future = executor.submit(self.extract_date, text)
            terms_future = executor.submit(self.extract_terms, text)
            memo_future = executor.submit(self.extract_memo, text)
            amount_future = executor.submit(self.extract_amount, text)
            
            # Get results from general extraction
            invoice_number = invoice_number_future.result()
            date = date_future.result()
            formatted_date = date.strftime('%-m/%-d/%y') if date else None
            
            # Override with vendor-specific data if available and valid
            if vendor_template_data:
                if 'invoice_number' in vendor_template_data and vendor_template_data['invoice_number']:
                    invoice_number = vendor_template_data['invoice_number']
                    logger.info(f"Used vendor template for invoice number: {invoice_number}")
                
                if 'date' in vendor_template_data and vendor_template_data['date']:
                    try:
                        parsed_date = parser.parse(vendor_template_data['date'])
                        formatted_date = parsed_date.strftime('%-m/%-d/%y')
                        logger.info(f"Used vendor template for date: {formatted_date}")
                    except:
                        pass  # Fall back to general extraction
                
                if 'amount' in vendor_template_data and vendor_template_data['amount']:
                    # Validate and format the amount
                    try:
                        amount_str = vendor_template_data['amount']
                        amount_val = float(re.sub(r'[\$,]', '', amount_str))
                        vendor_template_data['amount'] = "${:,.2f}".format(amount_val)
                        logger.info(f"Used vendor template for amount: {vendor_template_data['amount']}")
                    except:
                        pass  # Fall back to general extraction
            
            if not invoice_number:
                logger.warning(f"Could not extract invoice number from {pdf_path}")
                return None
            
            # Build the data dictionary
            data = {
                'Reference': invoice_number,
                'Invoice #': invoice_number,
                'Vendor': vendor_name,
                'Vendor ID': vendor_id,
                'Date': formatted_date,
                'Terms': terms_future.result(),
                'Memo': memo_future.result(),
                'Amount': vendor_template_data.get('amount') if vendor_template_data else amount_future.result(),
                'Expense Account': None,
                'Accnt ID': None,
                'NOTE': f"Vendor template used: {vendor_name}" if vendor_template_data else None,
                'Uploaded?': False
            }
            
            # Use enhanced subsidiary matching
            subsidiary, subsidiary_id = self._match_subsidiary(text, pdf_path, invoice_number)
            data['Subsidiary'] = subsidiary
            data['Subsidiary ID'] = subsidiary_id
            
            return data

    def update_excel(self, invoice_data):
        """
        Update the Excel file with extracted invoice data while preserving formatting.
        
        Args:
            invoice_data (dict): Extracted invoice data
        """
        try:
            # Load the workbook and get the template sheet
            workbook = load_workbook(self.excel_path)
            sheet = workbook['Master']
            
            # Find the first empty row
            row = 1
            while sheet.cell(row=row, column=1).value is not None:
                row += 1
            
            # Map data to columns (adjust column numbers based on your template)
            column_mapping = {
                'Reference': 1,
                'Invoice #': 2,
                'Vendor': 3,
                'Vendor ID': 4,
                'Subsidiary': 5,
                'Subsidiary ID': 6,
                'Date': 7,
                'Expense Account': 8,
                'Accnt ID': 9,
                'Terms': 10,
                'Memo': 11,
                'Amount': 12,
                'NOTE': 13,
                'Uploaded?': 14
            }
            
            # Copy formatting from the row above
            for col in range(1, 15):
                source_cell = sheet.cell(row=row-1, column=col)
                target_cell = sheet.cell(row=row, column=col)
                
                # Copy styles
                if source_cell.has_style:
                    target_cell.font = Font(name=source_cell.font.name, size=source_cell.font.size)
                    target_cell.border = Border(
                        left=source_cell.border.left,
                        right=source_cell.border.right,
                        top=source_cell.border.top,
                        bottom=source_cell.border.bottom
                    )
                    target_cell.alignment = Alignment(
                        horizontal=source_cell.alignment.horizontal,
                        vertical=source_cell.alignment.vertical
                    )
                    target_cell.number_format = source_cell.number_format
            
            # Write data while preserving formatting
            for field, column in column_mapping.items():
                cell = sheet.cell(row=row, column=column)
                value = invoice_data.get(field)
                
                # Format specific fields
                if field == 'Amount' and value is not None:
                    cell.value = value
                    cell.number_format = '#,##0.00'
                elif field == 'Date' and value is not None:
                    cell.value = value
                    cell.number_format = 'm/d/yy'
                else:
                    cell.value = value
            
            # Save the workbook
            workbook.save(self.excel_path)
            logger.info(f"Successfully updated Excel file: {self.excel_path}")
            
        except Exception as e:
            logger.error(f"Error updating Excel file: {str(e)}")

    def process_directory(self, invoice_dir):
        """Process invoices in parallel"""
        pdf_files = [f for f in os.listdir(invoice_dir) if f.lower().endswith('.pdf')]
        
        with concurrent.futures.ThreadPoolExecutor() as executor:
            # Process multiple invoices in parallel
            future_to_pdf = {
                executor.submit(self.process_invoice, os.path.join(invoice_dir, pdf)): pdf 
                for pdf in pdf_files
            }
            
            for future in concurrent.futures.as_completed(future_to_pdf):
                pdf = future_to_pdf[future]
                try:
                    invoice_data = future.result()
                    if invoice_data:
                        self.update_excel(invoice_data)
                    else:
                        logger.warning(f"Could not process invoice: {pdf}")
                except Exception as e:
                    logger.error(f"Error processing {pdf}: {str(e)}")

    def train_vendor_from_examples(self, vendor_name, training_examples):
        """
        Train the system on specific vendor invoices with known correct data
        
        Args:
            vendor_name: Name of the vendor to train
            training_examples: List of tuples (pdf_path, correct_data_dict)
                correct_data_dict should contain keys like:
                - 'invoice_number': '12345'
                - 'date': '1/15/23'
                - 'amount': '$1,234.56'
                - 'vendor': 'Vendor Name'
        """
        logger.info(f"Starting training for vendor: {vendor_name}")
        self.vendor_training_system.train_vendor(vendor_name, training_examples)
        logger.info(f"Training completed for vendor: {vendor_name}")
    
    def create_training_data_from_existing(self, invoice_dir, output_file="training_data_template.json"):
        """
        Create a training data template from existing processed invoices
        This helps you quickly set up training data
        """
        training_template = {}
        pdf_files = [f for f in os.listdir(invoice_dir) if f.lower().endswith('.pdf')]
        
        for pdf_file in pdf_files[:10]:  # Limit to first 10 for template
            pdf_path = os.path.join(invoice_dir, pdf_file)
            try:
                # Process with current system to get baseline data
                invoice_data = self.process_invoice(pdf_path)
                if invoice_data and invoice_data.get('Vendor'):
                    vendor_name = invoice_data['Vendor']
                    
                    if vendor_name not in training_template:
                        training_template[vendor_name] = []
                    
                    # Create template entry
                    template_entry = {
                        "pdf_path": pdf_path,
                        "correct_data": {
                            "invoice_number": invoice_data.get('Invoice #', 'NEEDS_CORRECTION'),
                            "date": invoice_data.get('Date', 'NEEDS_CORRECTION'),
                            "amount": invoice_data.get('Amount', 'NEEDS_CORRECTION'),
                            "vendor": vendor_name
                        },
                        "notes": "Please verify and correct the data above"
                    }
                    training_template[vendor_name].append(template_entry)
            except Exception as e:
                logger.error(f"Error creating template for {pdf_file}: {e}")
        
        # Save template
        with open(output_file, 'w') as f:
            json.dump(training_template, f, indent=2)
        
        logger.info(f"Created training template: {output_file}")
        logger.info("Please review and correct the data in this file, then use train_from_template()")
        return training_template
    
    def train_from_template(self, template_file="training_data_template.json"):
        """
        Train vendors from a corrected training template file
        """
        try:
            with open(template_file, 'r') as f:
                training_data = json.load(f)
            
            for vendor_name, examples in training_data.items():
                training_examples = []
                for example in examples:
                    pdf_path = example['pdf_path']
                    correct_data = example['correct_data']
                    
                    # Skip if data still needs correction
                    if any('NEEDS_CORRECTION' in str(v) for v in correct_data.values()):
                        logger.warning(f"Skipping {pdf_path} - data needs correction")
                        continue
                    
                    training_examples.append((pdf_path, correct_data))
                
                if training_examples:
                    self.train_vendor_from_examples(vendor_name, training_examples)
                    logger.info(f"Trained {vendor_name} with {len(training_examples)} examples")
        
        except Exception as e:
            logger.error(f"Error training from template: {e}")
    
    def get_training_status(self):
        """Get status of all trained vendors"""
        status = {}
        for vendor_name in self.vendor_training_system.vendor_templates:
            confidence = self.vendor_training_system.get_vendor_confidence(vendor_name)
            training_count = self.vendor_training_system.vendor_templates[vendor_name].get('training_count', 0)
            status[vendor_name] = {
                'confidence': confidence,
                'training_count': training_count,
                'status': 'Good' if confidence > 0.7 else 'Needs more training' if confidence > 0.3 else 'Poor'
            }
        return status

def main():
    excel_path = os.path.join("New Invoices", "AP NetSuite Upload Template.xlsx")
    invoice_dir = "New Invoices"  # Folder containing PDFs and Excel template
    
    processor = InvoiceProcessor(excel_path)
    processor.process_directory(invoice_dir)

if __name__ == "__main__":
    main() 
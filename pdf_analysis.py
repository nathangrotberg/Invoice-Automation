#!/usr/bin/env python3
"""
Comprehensive PDF Analysis Tool
Analyzes PDFs to determine optimal text extraction strategy
"""

import pdfplumber
import pytesseract
import os
import time
from pathlib import Path
import statistics

class PDFAnalyzer:
    def __init__(self):
        self.results = []
        
    def analyze_single_pdf(self, pdf_path):
        """Comprehensive analysis of a single PDF"""
        print(f"\n📄 Analyzing: {Path(pdf_path).name}")
        
        result = {
            'file': pdf_path,
            'filename': Path(pdf_path).name,
            'pages': 0,
            'direct_text_length': 0,
            'direct_extraction_time': 0,
            'ocr_time': 0,
            'text_quality_score': 0,
            'has_selectable_text': False,
            'recommended_method': 'unknown',
            'sample_text': '',
            'error': None
        }
        
        try:
            with pdfplumber.open(pdf_path) as pdf:
                result['pages'] = len(pdf.pages)
                
                # Test direct text extraction
                start_time = time.time()
                all_text = ""
                for page in pdf.pages:
                    # Try basic extraction
                    text = page.extract_text() or ""
                    all_text += text + "\n"
                
                result['direct_extraction_time'] = time.time() - start_time
                result['direct_text_length'] = len(all_text.strip())
                result['sample_text'] = all_text[:300].replace('\n', ' ').strip()
                
                # Determine if text extraction worked
                if result['direct_text_length'] > 100:
                    result['has_selectable_text'] = True
                    
                    # Calculate text quality score
                    # Higher score = better quality
                    words = all_text.split()
                    if len(words) > 0:
                        # Check for readable words vs gibberish
                        readable_words = sum(1 for word in words if len(word) > 2 and word.isalnum())
                        result['text_quality_score'] = (readable_words / len(words)) * 100
                    
                    result['recommended_method'] = 'direct_text'
                    print(f"  ✅ Direct text extraction successful")
                    print(f"  📊 Text length: {result['direct_text_length']} chars")
                    print(f"  🎯 Quality score: {result['text_quality_score']:.1f}%")
                    print(f"  ⏱️  Extraction time: {result['direct_extraction_time']:.2f}s")
                    
                else:
                    # Try OCR fallback
                    print(f"  ⚠️  Direct extraction failed, testing OCR...")
                    start_time = time.time()
                    
                    try:
                        first_page = pdf.pages[0]
                        pix = first_page.to_image()
                        img = pix.original
                        ocr_text = pytesseract.image_to_string(img)
                        result['ocr_time'] = time.time() - start_time
                        
                        if len(ocr_text.strip()) > 50:
                            result['recommended_method'] = 'ocr'
                            result['sample_text'] = ocr_text[:300].replace('\n', ' ').strip()
                            print(f"  🔍 OCR successful")
                            print(f"  ⏱️  OCR time: {result['ocr_time']:.2f}s")
                        else:
                            result['recommended_method'] = 'failed'
                            print(f"  ❌ Both methods failed")
                            
                    except Exception as ocr_error:
                        result['error'] = f"OCR failed: {str(ocr_error)}"
                        result['recommended_method'] = 'failed'
                        print(f"  ❌ OCR failed: {ocr_error}")
                
        except Exception as e:
            result['error'] = str(e)
            print(f"  ❌ Analysis failed: {e}")
        
        self.results.append(result)
        return result
    
    def analyze_directory(self, directory_path):
        """Analyze all PDFs in a directory"""
        print(f"🔍 Analyzing PDFs in: {directory_path}")
        
        pdf_files = list(Path(directory_path).glob("*.pdf"))
        print(f"📁 Found {len(pdf_files)} PDF files")
        
        for pdf_file in pdf_files[:10]:  # Limit to first 10 for quick analysis
            self.analyze_single_pdf(str(pdf_file))
    
    def generate_report(self):
        """Generate comprehensive analysis report"""
        if not self.results:
            print("No results to analyze")
            return
        
        print(f"\n{'='*60}")
        print(f"📊 COMPREHENSIVE PDF ANALYSIS REPORT")
        print(f"{'='*60}")
        
        total_files = len(self.results)
        direct_text_files = sum(1 for r in self.results if r['recommended_method'] == 'direct_text')
        ocr_files = sum(1 for r in self.results if r['recommended_method'] == 'ocr')
        failed_files = sum(1 for r in self.results if r['recommended_method'] == 'failed')
        
        print(f"📈 SUMMARY:")
        print(f"  Total files analyzed: {total_files}")
        print(f"  Direct text extraction: {direct_text_files} ({direct_text_files/total_files*100:.1f}%)")
        print(f"  OCR required: {ocr_files} ({ocr_files/total_files*100:.1f}%)")
        print(f"  Failed extraction: {failed_files} ({failed_files/total_files*100:.1f}%)")
        
        # Performance analysis
        direct_times = [r['direct_extraction_time'] for r in self.results if r['direct_extraction_time'] > 0]
        if direct_times:
            avg_direct_time = statistics.mean(direct_times)
            print(f"  Average direct extraction time: {avg_direct_time:.2f}s")
        
        # Quality analysis
        quality_scores = [r['text_quality_score'] for r in self.results if r['text_quality_score'] > 0]
        if quality_scores:
            avg_quality = statistics.mean(quality_scores)
            print(f"  Average text quality score: {avg_quality:.1f}%")
        
        print(f"\n🎯 RECOMMENDATION:")
        if direct_text_files > total_files * 0.8:
            print(f"  ✅ OPTIMIZE FOR DIRECT TEXT EXTRACTION")
            print(f"  • {direct_text_files/total_files*100:.0f}% of PDFs are text-based")
            print(f"  • Remove OCR dependencies for better performance")
            print(f"  • Focus on optimizing pdfplumber settings")
        elif ocr_files > total_files * 0.5:
            print(f"  🔍 OCR-HEAVY APPROACH NEEDED")
            print(f"  • {ocr_files/total_files*100:.0f}% of PDFs require OCR")
            print(f"  • Keep current hybrid approach")
            print(f"  • Optimize OCR settings")
        else:
            print(f"  ⚖️  BALANCED HYBRID APPROACH")
            print(f"  • Mixed PDF types require flexible handling")
            print(f"  • Current approach is appropriate")
        
        print(f"\n📋 DETAILED RESULTS:")
        for result in self.results:
            status = {
                'direct_text': '✅ TEXT',
                'ocr': '🔍 OCR',
                'failed': '❌ FAIL'
            }.get(result['recommended_method'], '❓ UNK')
            
            print(f"  {status} {result['filename'][:40]:<40} "
                  f"({result['direct_text_length']:>5} chars, "
                  f"{result['direct_extraction_time']:.2f}s)")

def main():
    analyzer = PDFAnalyzer()
    
    # Analyze the invoice directory
    invoice_dir = "New Invoices"
    if os.path.exists(invoice_dir):
        analyzer.analyze_directory(invoice_dir)
        analyzer.generate_report()
    else:
        print(f"❌ Directory not found: {invoice_dir}")

if __name__ == "__main__":
    main()
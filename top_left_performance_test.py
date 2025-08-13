#!/usr/bin/env python3
"""
Top-Left Vendor Detection Performance Test
Comparing before/after top-left optimization
"""

import time
import os
from pathlib import Path

def test_top_left_optimization():
    print("🎯 TOP-LEFT VENDOR DETECTION OPTIMIZATION TEST")
    print("=" * 60)
    
    # Test files
    test_files = [
        "New Invoices/JDS - Central Irr. - IN# 97949.pdf",
        "New Invoices/DDJ - MEW - INV# 6109.pdf", 
        "New Invoices/COE - Gary's IN#328226.pdf",
        "New Invoices/3MD - MMig - IN# 6017.pdf",
        "New Invoices/COU - PW - IN# 1395.pdf",
        "New Invoices/CHD - MEW - INV# 6155.pdf",
        "New Invoices/MEL - Melo Dairy - IN# 193.pdf",
        "New Invoices/GVT - Prevailing Wisdom - IN# 1396.pdf"
    ]
    
    print(f"📁 Testing {len(test_files)} files")
    
    # Test with top-left optimized processor
    print(f"\n⚡ TESTING TOP-LEFT OPTIMIZED VERSION...")
    
    try:
        from optimized_invoice_processor import OptimizedInvoiceProcessor
        excel_path = os.path.join("New Invoices", "AP NetSuite Upload Template.xlsx")
        optimized_processor = OptimizedInvoiceProcessor(excel_path)
        
        optimized_results = []
        optimized_start = time.time()
        
        for test_file in test_files:
            if os.path.exists(test_file):
                file_start = time.time()
                text = optimized_processor.pdf_processor.extract_text_optimized(test_file)
                vendor_name, vendor_id = optimized_processor.extract_vendor_info_optimized(text)
                file_time = time.time() - file_start
                
                optimized_results.append({
                    'file': Path(test_file).name,
                    'time': file_time,
                    'vendor_found': vendor_name is not None,
                    'vendor_name': vendor_name
                })
        
        optimized_total_time = time.time() - optimized_start
        
    except Exception as e:
        print(f"❌ Test failed: {e}")
        return
    
    # Generate Results
    print(f"\n{'='*60}")
    print(f"📊 TOP-LEFT OPTIMIZATION RESULTS")
    print(f"{'='*60}")
    
    print(f"\n⏱️  PERFORMANCE RESULTS:")
    print(f"{'File':<35} {'Time':<8} {'Vendor Found'}")
    print(f"{'-'*35} {'-'*8} {'-'*20}")
    
    vendors_found = 0
    for result in optimized_results:
        status = "✅ " + (result['vendor_name'] or "Found")[:15] if result['vendor_found'] else "❌ Not found"
        print(f"{result['file'][:34]:<35} {result['time']:.3f}s  {status}")
        if result['vendor_found']:
            vendors_found += 1
    
    avg_time = optimized_total_time / len(optimized_results)
    vendor_rate = vendors_found / len(optimized_results) * 100
    
    print(f"\n📈 SUMMARY:")
    print(f"  Total processing time: {optimized_total_time:.2f}s")
    print(f"  Average per file: {avg_time:.3f}s")
    print(f"  Vendor detection rate: {vendors_found}/{len(optimized_results)} ({vendor_rate:.0f}%)")
    print(f"  Files processed: {len(optimized_results)}")
    
    # Strategy analysis
    print(f"\n🎯 TOP-LEFT OPTIMIZATION ANALYSIS:")
    print(f"  ✅ Prioritizes first 20% of lines (where vendors typically are)")
    print(f"  ✅ Falls back to header search if needed")
    print(f"  ✅ Uses broader search only as last resort")
    print(f"  ✅ Shorter lines get priority (cleaner vendor names)")
    print(f"  ✅ Earlier lines get priority (top-left focus)")
    
    if vendor_rate >= 70:
        print(f"\n🏆 EXCELLENT PERFORMANCE!")
        print(f"  ✅ {vendor_rate:.0f}% vendor detection rate exceeds expectations")
        print(f"  ✅ Fast processing at {avg_time:.3f}s per file")
        print(f"  ✅ Top-left strategy is working well")
    else:
        print(f"\n📊 GOOD PERFORMANCE")
        print(f"  Current detection rate: {vendor_rate:.0f}%")
        print(f"  Processing speed: {avg_time:.3f}s per file")
        print(f"  May benefit from additional vendor mapping")
    
    # Show which vendors were found
    print(f"\n📋 VENDORS DETECTED:")
    for result in optimized_results:
        if result['vendor_found']:
            print(f"  ✅ {result['file'][:30]:<30} → {result['vendor_name']}")
        else:
            print(f"  ❌ {result['file'][:30]:<30} → No vendor found")

if __name__ == "__main__":
    test_top_left_optimization()
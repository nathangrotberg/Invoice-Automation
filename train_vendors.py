#!/usr/bin/env python3
"""
Vendor Training Script for Invoice Processing System

This script helps you train the invoice processor to better recognize
vendor-specific invoice formats by learning from example invoices.

Usage:
    python train_vendors.py --create-template  # Create training template
    python train_vendors.py --train            # Train from corrected template
    python train_vendors.py --status           # Check training status
"""

import os
import sys
import argparse
import json
from invoice_processor import InvoiceProcessor

def create_training_template():
    """Create a training template from existing invoices"""
    print("\n🎯 Creating Training Template...")
    print("=" * 50)
    
    # Initialize processor
    excel_path = os.path.join("New Invoices", "AP NetSuite Upload Template.xlsx")
    invoice_dir = "New Invoices"
    processor = InvoiceProcessor(excel_path)
    
    # Create template
    template = processor.create_training_data_from_existing(invoice_dir)
    
    print(f"\n✅ Training template created: training_data_template.json")
    print(f"📊 Found {len(template)} unique vendors")
    
    for vendor, examples in template.items():
        print(f"   • {vendor}: {len(examples)} invoice(s)")
    
    print("\n📝 Next Steps:")
    print("1. Open 'training_data_template.json' in a text editor")
    print("2. Review and correct any data marked as 'NEEDS_CORRECTION'")
    print("3. Run: python train_vendors.py --train")
    print("\n💡 Focus on your top 10-20 most common vendors for best results!")

def train_from_template():
    """Train vendors from the corrected template"""
    template_file = "training_data_template.json"
    
    if not os.path.exists(template_file):
        print(f"❌ Error: {template_file} not found!")
        print("Please run: python train_vendors.py --create-template first")
        return
    
    print("\n🚀 Training Vendor Recognition System...")
    print("=" * 50)
    
    # Initialize processor
    excel_path = os.path.join("New Invoices", "AP NetSuite Upload Template.xlsx")
    processor = InvoiceProcessor(excel_path)
    
    # Train from template
    processor.train_from_template(template_file)
    
    print("\n✅ Training completed!")
    print("🔄 The system will now use vendor-specific templates when available")

def show_training_status():
    """Show current training status for all vendors"""
    print("\n📊 Vendor Training Status")
    print("=" * 50)
    
    # Initialize processor
    excel_path = os.path.join("New Invoices", "AP NetSuite Upload Template.xlsx")
    processor = InvoiceProcessor(excel_path)
    
    status = processor.get_training_status()
    
    if not status:
        print("No vendors have been trained yet.")
        print("Run: python train_vendors.py --create-template to get started")
        return
    
    # Sort by confidence score
    sorted_vendors = sorted(status.items(), key=lambda x: x[1]['confidence'], reverse=True)
    
    print(f"{'Vendor':<30} {'Training Count':<15} {'Confidence':<12} {'Status'}")
    print("-" * 70)
    
    for vendor, info in sorted_vendors:
        vendor_display = vendor[:28] + ".." if len(vendor) > 30 else vendor
        confidence_pct = f"{info['confidence']*100:.1f}%"
        status_icon = "🟢" if info['status'] == 'Good' else "🟡" if info['status'] == 'Needs more training' else "🔴"
        
        print(f"{vendor_display:<30} {info['training_count']:<15} {confidence_pct:<12} {status_icon} {info['status']}")
    
    print(f"\nTotal trained vendors: {len(status)}")
    good_vendors = sum(1 for v in status.values() if v['status'] == 'Good')
    print(f"Well-trained vendors: {good_vendors}")

def manual_training_example():
    """Show an example of manual training for specific vendors"""
    print("\n📚 Manual Training Example")
    print("=" * 50)
    print("""
For advanced users, you can manually train specific vendors:

from invoice_processor import InvoiceProcessor

processor = InvoiceProcessor("path/to/excel.xlsx")

# Train a specific vendor with known correct data
training_examples = [
    ("path/to/invoice1.pdf", {
        "invoice_number": "INV-12345",
        "date": "1/15/2024",
        "amount": "$1,234.56",
        "vendor": "Central Valley Disposal"
    }),
    ("path/to/invoice2.pdf", {
        "invoice_number": "INV-12346", 
        "date": "1/20/2024",
        "amount": "$987.65",
        "vendor": "Central Valley Disposal"
    })
]

processor.train_vendor_from_examples("Central Valley Disposal", training_examples)
    """)

def main():
    parser = argparse.ArgumentParser(description="Train vendor recognition for invoice processing")
    parser.add_argument("--create-template", action="store_true", 
                       help="Create training template from existing invoices")
    parser.add_argument("--train", action="store_true",
                       help="Train vendors from corrected template")
    parser.add_argument("--status", action="store_true",
                       help="Show training status for all vendors")
    parser.add_argument("--example", action="store_true",
                       help="Show manual training example")
    
    args = parser.parse_args()
    
    if args.create_template:
        create_training_template()
    elif args.train:
        train_from_template()
    elif args.status:
        show_training_status()
    elif args.example:
        manual_training_example()
    else:
        print("🎯 Invoice Vendor Training System")
        print("=" * 40)
        print("This tool helps train the invoice processor to better recognize")
        print("vendor-specific invoice formats for improved accuracy.")
        print("\nAvailable commands:")
        print("  --create-template  Create training template from existing invoices")
        print("  --train           Train from corrected template")
        print("  --status          Show training status")
        print("  --example         Show manual training example")
        print("\nStart with: python train_vendors.py --create-template")

if __name__ == "__main__":
    main() 
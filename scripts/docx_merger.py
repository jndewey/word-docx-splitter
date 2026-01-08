#!/usr/bin/env python3
"""
Word Document Merger
Reassembles split .docx files back into a single document.

Usage:
    python docx_merger.py split_output/ -o merged_document.docx
    python docx_merger.py file1.docx file2.docx file3.docx -o merged.docx
"""

import argparse
import os
import zipfile
import shutil
from pathlib import Path
from copy import deepcopy
from lxml import etree
from docx.oxml.ns import qn
import tempfile
import re


class DocxMerger:
    """Merges multiple Word documents while preserving formatting."""
    
    def __init__(self):
        self.namespaces = {
            'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        }
    
    def extract_docx(self, docx_path: Path, target_dir: Path):
        """Extract a .docx file to a directory."""
        with zipfile.ZipFile(docx_path, 'r') as zip_ref:
            zip_ref.extractall(target_dir)
    
    def create_docx(self, source_dir: Path, output_path: Path):
        """Create a .docx file from an extracted directory."""
        with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
            for file_path in source_dir.rglob('*'):
                if file_path.is_file():
                    arcname = file_path.relative_to(source_dir)
                    zipf.write(file_path, arcname)
    
    def get_body_children(self, tree) -> list:
        """Get all children of the w:body element, excluding sectPr."""
        body = tree.find('.//w:body', self.namespaces)
        children = []
        sect_pr = None
        for child in list(body):
            if child.tag == qn('w:sectPr'):
                sect_pr = child
            else:
                children.append(child)
        return children, sect_pr
    
    def merge_documents(
        self,
        input_files: list,
        output_path: str,
        add_page_breaks: bool = False,
        skip_duplicate_headers: bool = True
    ) -> Path:
        """
        Merge multiple .docx files into a single document.
        
        Args:
            input_files: List of paths to .docx files (in order)
            output_path: Path for the output merged document
            add_page_breaks: If True, add page breaks between documents
            skip_duplicate_headers: If True, skip preamble content in subsequent docs
            
        Returns:
            Path to the merged document
        """
        if not input_files:
            raise ValueError("No input files provided")
        
        output_path = Path(output_path)
        
        # Use the first document as the template (preserves styles, settings)
        temp_dir = Path(tempfile.mkdtemp())
        base_dir = temp_dir / "merged"
        
        try:
            # Extract the first document as our base
            self.extract_docx(input_files[0], base_dir)
            base_tree = etree.parse(str(base_dir / "word" / "document.xml"))
            base_body = base_tree.find('.//w:body', self.namespaces)
            
            # Get the sectPr from the base document
            sect_pr = None
            for child in list(base_body):
                if child.tag == qn('w:sectPr'):
                    sect_pr = deepcopy(child)
                    base_body.remove(child)
            
            # Track preamble content from first doc to detect duplicates
            first_doc_children, _ = self.get_body_children(base_tree)
            preamble_texts = set()
            if skip_duplicate_headers and len(input_files) > 1:
                # Get text content of first few paragraphs to detect preamble
                for child in first_doc_children[:10]:
                    text = ''.join(child.itertext()).strip()
                    if text:
                        preamble_texts.add(text)
            
            print(f"Base document: {input_files[0].name}")
            
            # Merge additional documents
            for i, docx_path in enumerate(input_files[1:], start=2):
                print(f"Merging: {docx_path.name}")
                
                # Extract the document to merge
                merge_temp = temp_dir / f"merge_{i}"
                self.extract_docx(docx_path, merge_temp)
                
                merge_tree = etree.parse(str(merge_temp / "word" / "document.xml"))
                merge_children, _ = self.get_body_children(merge_tree)
                
                # Add page break if requested
                if add_page_breaks:
                    page_break_para = etree.Element(qn('w:p'))
                    page_break_run = etree.SubElement(page_break_para, qn('w:r'))
                    etree.SubElement(page_break_run, qn('w:br'), {qn('w:type'): 'page'})
                    base_body.append(page_break_para)
                
                # Add content from this document
                for child in merge_children:
                    # Skip if this looks like duplicate preamble content
                    if skip_duplicate_headers:
                        text = ''.join(child.itertext()).strip()
                        if text in preamble_texts:
                            continue
                    
                    base_body.append(deepcopy(child))
                
                # Clean up temp directory
                shutil.rmtree(merge_temp)
            
            # Re-add the sectPr at the end
            if sect_pr is not None:
                base_body.append(sect_pr)
            
            # Write the merged document.xml
            base_tree.write(
                str(base_dir / "word" / "document.xml"),
                xml_declaration=True,
                encoding='UTF-8',
                standalone=True
            )
            
            # Create the output .docx
            self.create_docx(base_dir, output_path)
            
            print(f"\nCreated merged document: {output_path}")
            return output_path
            
        finally:
            # Clean up
            if temp_dir.exists():
                shutil.rmtree(temp_dir)


def natural_sort_key(path: Path) -> tuple:
    """Sort key for natural ordering of filenames (01, 02, ... 10, 11)."""
    def convert(text):
        return int(text) if text.isdigit() else text.lower()
    return tuple(convert(c) for c in re.split(r'(\d+)', path.name))


def main():
    parser = argparse.ArgumentParser(
        description='Merge multiple Word documents into a single document.'
    )
    parser.add_argument(
        'inputs',
        nargs='+',
        help='Input .docx files or directory containing .docx files'
    )
    parser.add_argument(
        '-o', '--output',
        required=True,
        help='Output path for merged document'
    )
    parser.add_argument(
        '--page-breaks',
        action='store_true',
        help='Add page breaks between merged documents'
    )
    parser.add_argument(
        '--include-duplicates',
        action='store_true',
        help='Include duplicate preamble/header content from each document'
    )
    
    args = parser.parse_args()
    
    # Collect input files
    input_files = []
    for input_path in args.inputs:
        path = Path(input_path)
        if path.is_dir():
            # Get all .docx files in the directory
            docx_files = list(path.glob('*.docx'))
            docx_files.sort(key=natural_sort_key)
            input_files.extend(docx_files)
        elif path.is_file() and path.suffix.lower() == '.docx':
            input_files.append(path)
        else:
            print(f"Warning: Skipping {input_path} (not a .docx file or directory)")
    
    if not input_files:
        print("Error: No .docx files found")
        return 1
    
    print(f"Found {len(input_files)} documents to merge:")
    for f in input_files:
        print(f"  - {f.name}")
    print()
    
    merger = DocxMerger()
    merger.merge_documents(
        input_files,
        args.output,
        add_page_breaks=args.page_breaks,
        skip_duplicate_headers=not args.include_duplicates
    )
    
    return 0


if __name__ == '__main__':
    exit(main())

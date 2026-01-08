#!/usr/bin/env python3
"""
Word Document Splitter
Splits large .docx files into smaller documents while preserving formatting.

Usage:
    python docx_splitter.py input.docx --split-on "Heading 1"
    python docx_splitter.py input.docx --pattern "ARTICLE"
    python docx_splitter.py input.docx --split-on "Heading 2" --output-dir ./chunks
"""

import argparse
import re
import os
import zipfile
import shutil
from pathlib import Path
from copy import deepcopy
from docx import Document
from docx.shared import Pt, Inches
from docx.oxml import parse_xml
from docx.oxml.ns import qn, nsmap
from lxml import etree
import tempfile


class DocxSplitter:
    """Splits Word documents while preserving formatting and styles."""
    
    def __init__(self, input_path: str):
        self.input_path = Path(input_path)
        self.doc = Document(input_path)
        self.temp_dir = None
        
    def get_paragraph_style_name(self, para) -> str:
        """Get the style name of a paragraph."""
        if para.style:
            return para.style.name
        return ""
    
    def get_paragraph_text(self, para) -> str:
        """Get the full text of a paragraph."""
        return para.text.strip()
    
    def find_split_points_by_style(self, style_name: str) -> list:
        """
        Find paragraph indices where splits should occur based on style name.
        Returns list of (index, title) tuples.
        """
        split_points = []
        for i, para in enumerate(self.doc.paragraphs):
            para_style = self.get_paragraph_style_name(para)
            if para_style.lower() == style_name.lower():
                title = self.get_paragraph_text(para) or f"Section_{i}"
                split_points.append((i, title))
        return split_points
    
    def find_split_points_by_pattern(self, pattern: str) -> list:
        """
        Find paragraph indices where splits should occur based on text pattern.
        Returns list of (index, title) tuples.
        """
        split_points = []
        regex = re.compile(pattern, re.IGNORECASE)
        for i, para in enumerate(self.doc.paragraphs):
            text = self.get_paragraph_text(para)
            if regex.search(text):
                # Clean title for filename
                title = text[:50].strip() or f"Section_{i}"
                split_points.append((i, title))
        return split_points
    
    def sanitize_filename(self, name: str) -> str:
        """Convert a title to a safe filename."""
        # Remove or replace invalid characters
        name = re.sub(r'[<>:"/\\|?*]', '', name)
        name = re.sub(r'\s+', '_', name)
        name = re.sub(r'[^\w\-_.]', '', name)
        return name[:100]  # Limit length
    
    def extract_docx_structure(self) -> Path:
        """Extract the .docx ZIP archive to a temp directory."""
        self.temp_dir = Path(tempfile.mkdtemp())
        with zipfile.ZipFile(self.input_path, 'r') as zip_ref:
            zip_ref.extractall(self.temp_dir)
        return self.temp_dir
    
    def create_child_document_from_template(self, output_path: Path):
        """
        Create a new document that inherits all styles, numbering, and settings
        from the original document.
        """
        # Copy the entire extracted structure
        child_temp = Path(tempfile.mkdtemp())
        shutil.copytree(self.temp_dir, child_temp / "docx_content", dirs_exist_ok=True)
        
        return child_temp / "docx_content"
    
    def get_document_xml_tree(self, extracted_path: Path):
        """Parse the document.xml file."""
        doc_xml_path = extracted_path / "word" / "document.xml"
        tree = etree.parse(str(doc_xml_path))
        return tree
    
    def get_body_element(self, tree):
        """Get the w:body element from the document tree."""
        namespaces = {
            'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        }
        body = tree.find('.//w:body', namespaces)
        return body
    
    def split_document(
        self,
        split_on_style: str = None,
        pattern: str = None,
        output_dir: str = None,
        keep_header_in_all: bool = True
    ) -> list:
        """
        Split the document into multiple smaller documents.
        
        Args:
            split_on_style: Style name to split on (e.g., "Heading 1")
            pattern: Regex pattern to split on (e.g., "ARTICLE")
            output_dir: Directory to save output files
            keep_header_in_all: If True, content before first split point is included in all docs
            
        Returns:
            List of output file paths
        """
        # Determine split points
        if split_on_style:
            split_points = self.find_split_points_by_style(split_on_style)
        elif pattern:
            split_points = self.find_split_points_by_pattern(pattern)
        else:
            raise ValueError("Must specify either split_on_style or pattern")
        
        if not split_points:
            print(f"No split points found. Document will not be split.")
            return []
        
        print(f"Found {len(split_points)} split points:")
        for idx, title in split_points:
            print(f"  - Paragraph {idx}: {title[:60]}...")
        
        # Set up output directory
        if output_dir:
            output_path = Path(output_dir)
        else:
            output_path = self.input_path.parent / f"{self.input_path.stem}_split"
        output_path.mkdir(parents=True, exist_ok=True)
        
        # Extract the original document structure
        self.extract_docx_structure()
        
        try:
            output_files = []
            namespaces = {
                'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
            }
            
            # Parse the original document.xml
            orig_tree = self.get_document_xml_tree(self.temp_dir)
            orig_body = self.get_body_element(orig_tree)
            
            # Get all paragraph elements (w:p) and other body children
            body_children = list(orig_body)
            
            # Build a mapping from python-docx paragraph index to XML element index
            # We need to account for tables and other elements
            para_to_xml_idx = []
            xml_idx = 0
            for child in body_children:
                if child.tag == qn('w:p'):
                    para_to_xml_idx.append(xml_idx)
                xml_idx += 1
            
            # Add implicit end point
            split_points_with_end = split_points + [(len(self.doc.paragraphs), "END")]
            
            # Determine header content (content before first split)
            header_end_xml_idx = para_to_xml_idx[split_points[0][0]] if split_points else 0
            header_elements = body_children[:header_end_xml_idx]
            
            # Create each split document
            for i, (start_para_idx, title) in enumerate(split_points):
                # Determine XML indices for this chunk
                start_xml_idx = para_to_xml_idx[start_para_idx]
                
                if i + 1 < len(split_points):
                    end_para_idx = split_points[i + 1][0]
                    end_xml_idx = para_to_xml_idx[end_para_idx]
                else:
                    # Last chunk - go to end (but exclude sectPr if present)
                    end_xml_idx = len(body_children)
                
                # Create child document from template
                child_dir = self.create_child_document_from_template(output_path)
                
                # Parse the child's document.xml
                child_tree = self.get_document_xml_tree(child_dir)
                child_body = self.get_body_element(child_tree)
                
                # Get the sectPr element (section properties) - should be last
                sect_pr = None
                for child in list(child_body):
                    if child.tag == qn('w:sectPr'):
                        sect_pr = deepcopy(child)
                
                # Clear the body
                for child in list(child_body):
                    child_body.remove(child)
                
                # Add header content if requested and this isn't the first section
                # For the first section, header IS the content before it
                if keep_header_in_all and i > 0 and header_elements:
                    for elem in header_elements:
                        child_body.append(deepcopy(elem))
                
                # Add this chunk's content
                chunk_elements = body_children[start_xml_idx:end_xml_idx]
                for elem in chunk_elements:
                    child_body.append(deepcopy(elem))
                
                # Re-add sectPr at the end
                if sect_pr is not None:
                    child_body.append(sect_pr)
                
                # Write the modified document.xml
                doc_xml_path = child_dir / "word" / "document.xml"
                child_tree.write(
                    str(doc_xml_path),
                    xml_declaration=True,
                    encoding='UTF-8',
                    standalone=True
                )
                
                # Create the output .docx file
                safe_title = self.sanitize_filename(title)
                output_filename = f"{i+1:02d}_{safe_title}.docx"
                output_file = output_path / output_filename
                
                # Zip the directory back into a .docx
                self._create_docx_from_dir(child_dir, output_file)
                
                # Clean up temp child directory
                shutil.rmtree(child_dir.parent)
                
                output_files.append(output_file)
                print(f"Created: {output_file}")
            
            # Optionally create a header-only document if there's content before first split
            if header_elements and len(header_elements) > 0:
                child_dir = self.create_child_document_from_template(output_path)
                child_tree = self.get_document_xml_tree(child_dir)
                child_body = self.get_body_element(child_tree)
                
                # Get sectPr
                sect_pr = None
                for child in list(child_body):
                    if child.tag == qn('w:sectPr'):
                        sect_pr = deepcopy(child)
                
                # Clear and add header content
                for child in list(child_body):
                    child_body.remove(child)
                for elem in header_elements:
                    child_body.append(deepcopy(elem))
                if sect_pr is not None:
                    child_body.append(sect_pr)
                
                doc_xml_path = child_dir / "word" / "document.xml"
                child_tree.write(
                    str(doc_xml_path),
                    xml_declaration=True,
                    encoding='UTF-8',
                    standalone=True
                )
                
                output_file = output_path / "00_Preamble.docx"
                self._create_docx_from_dir(child_dir, output_file)
                shutil.rmtree(child_dir.parent)
                
                output_files.insert(0, output_file)
                print(f"Created: {output_file}")
            
            return output_files
            
        finally:
            # Clean up main temp directory
            if self.temp_dir and self.temp_dir.exists():
                shutil.rmtree(self.temp_dir)
    
    def _create_docx_from_dir(self, source_dir: Path, output_path: Path):
        """Create a .docx file from an extracted directory structure."""
        with zipfile.ZipFile(output_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
            for file_path in source_dir.rglob('*'):
                if file_path.is_file():
                    arcname = file_path.relative_to(source_dir)
                    zipf.write(file_path, arcname)


def main():
    parser = argparse.ArgumentParser(
        description='Split large Word documents into smaller chunks while preserving formatting.'
    )
    parser.add_argument('input_file', help='Path to the input .docx file')
    parser.add_argument(
        '--split-on', '-s',
        dest='split_style',
        help='Style name to split on (e.g., "Heading 1", "Heading 2")'
    )
    parser.add_argument(
        '--pattern', '-p',
        help='Regex pattern to split on (e.g., "ARTICLE", "^SECTION \\d+")'
    )
    parser.add_argument(
        '--output-dir', '-o',
        help='Output directory for split files (default: <input>_split/)'
    )
    parser.add_argument(
        '--no-header',
        action='store_true',
        help='Do not include preamble/header content in each split document'
    )
    parser.add_argument(
        '--list-styles',
        action='store_true',
        help='List all paragraph styles used in the document and exit'
    )
    
    args = parser.parse_args()
    
    if not os.path.exists(args.input_file):
        print(f"Error: File not found: {args.input_file}")
        return 1
    
    splitter = DocxSplitter(args.input_file)
    
    if args.list_styles:
        # List all styles in the document
        styles_used = {}
        for para in splitter.doc.paragraphs:
            style = splitter.get_paragraph_style_name(para)
            text_preview = splitter.get_paragraph_text(para)[:50]
            if style not in styles_used:
                styles_used[style] = []
            if len(styles_used[style]) < 3:  # Show up to 3 examples
                styles_used[style].append(text_preview)
        
        print("\nStyles found in document:")
        print("-" * 60)
        for style, examples in sorted(styles_used.items()):
            print(f"\n{style or '(No style)'}:")
            for ex in examples:
                if ex:
                    print(f"    • {ex}...")
        return 0
    
    if not args.split_style and not args.pattern:
        print("Error: Must specify either --split-on or --pattern")
        parser.print_help()
        return 1
    
    output_files = splitter.split_document(
        split_on_style=args.split_style,
        pattern=args.pattern,
        output_dir=args.output_dir,
        keep_header_in_all=not args.no_header
    )
    
    if output_files:
        print(f"\nSuccessfully created {len(output_files)} documents.")
    
    return 0


if __name__ == '__main__':
    exit(main())

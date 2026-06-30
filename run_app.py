from pdf_processor import PDFProcessor
from table_extractor import TableExtractor
from table_merger import TableMerger
from excel_writer import ExcelWriter

pdf_path = r"C:\path\to\your.pdf"

with PDFProcessor(pdf_path) as processor:
    info = processor.open()
    if info.password_required:
        processor.unlock("your_password")

    extractor = TableExtractor(processor)
    raw_tables = extractor.extract_all()

    merger = TableMerger(raw_tables)
    merged_tables, _ = merger.merge()

    writer = ExcelWriter(pdf_path)
    output_path = writer.write(merged_tables)

    print("Excel created:", output_path)

from collections.abc import Generator, Iterator
from itertools import islice
from pathlib import Path
from typing import Any, Tuple, Sequence, List
import openpyxl
import time

def stream_xlsx_row(file_path: Path, sheet_name: str | None = None)->Generator[Tuple[Any, ...]]:
    """Streams rows one-by-one from an XLSX file in read-only mode."""
    # read_only=True enables streaming XML parsing under the hood

    workbook = openpyxl.load_workbook(filename=file_path, read_only=True, data_only=True)
    sheet = workbook[sheet_name] if sheet_name else workbook.active

    if not sheet:
        raise ValueError("Target worksheet not found...")

    for row in sheet.iter_rows(values_only=True):
        yield row

    workbook.close()


def chunked_iterable(iterable: Iterator[Any], chunk_size: int)->Generator[list[Any], None, None]:
    """Yields successive chunks of a given size from an iterator."""
    while batch:= list(islice(iterable, chunk_size)):
        yield batch


def write_xlsx_chunk(output_path: Path, header: Sequence[Any] | None, rows: Sequence[Sequence[Any]])->Path:
    """Writes a chunk of rows to a new XLSX file using openpyxl's write-only mode.

        Args:
            output_path: Target Path where the .xlsx file will be saved.
            header: Optional sequence of column headers to prepend.
            rows: Sequence of row tuples/lists to write.

        Returns:
            The Path to the written file.
        """
    new_wb = openpyxl.Workbook(write_only=True)
    new_sheet = new_wb.create_sheet()

    if header:
        new_sheet.append(list(header))

    for row in rows:
        new_sheet.append(list(row))

    # Ensure parent directory exists before saving
    output_path.parent.mkdir(parents=True, exist_ok=True)
    new_wb.save(output_path)
    new_wb.close()

    return output_path


def split_xlsx(source_file: str | Path, output_dir: str | Path, chunk_size: int = 2000, sheet_name: str | None = None,
               file_prefix: str = "chunk", padding:int=4) -> List[Path]:
    """Splits a large xlsx file into smaller chunked xlsx files.
        Preserve the header row across all output file and enforce zero-padded

    Args:
        source_file: Path to the source .xlsx file.
        output_dir: Directory where chunk files will be written.
        chunk_size: Maximum number of data rows (excluding header) per chunk.
        sheet_name: Specific sheet to process. Defaults to the active sheet.
        file_prefix: Base name for generated chunk files.
        padding: Number of digits to pad chunk indices (e.g., 4 yields '0001').

    Returns:
        List of Path objects for all successfully generated chunks.

    Raises:
        FileNotFoundError: If the source_file does not exist.
        ValueError: If chunk_size <= 0 or sheet is completely empty.
    """
    src = Path(source_file)
    out = Path(output_dir)

    if not src.is_file():
        raise FileNotFoundError(f"Source file not found {src.resolve()}")

    if chunk_size <=0:
        raise ValueError(f"Chunk size must be positive. Got {chunk_size}")

    out.mkdir(parents=True, exist_ok=True)

    #Initialize ready one stream
    row_stream = stream_xlsx_row(src, sheet_name=sheet_name)

    #print(row_stream)

    # Step A: Isolate the header row
    header = next(row_stream)

    if header is None:
        raise ValueError(f"The sheet in {src.name} is empty.")

    # Step B: Batch stream rows and dispatch to writer
    generated_files: List[Path] = []

    # enumerate starting at 1 for clean 1-based indexing
    for chunk_idx, chunk_row in enumerate(chunked_iterable(row_stream, chunk_size), start=1):
        chunk_filename = f"{file_prefix}_{src.name}_{chunk_idx:0{padding}d}.xlsx"
        target_path = out / chunk_filename

        write_xlsx_chunk(output_path=target_path, header=header, rows=chunk_row)
        generated_files.append(target_path)

    return generated_files



if __name__ == "__main__":
    source = Path(r"C:\Portico-Project\python-tool-testing\Books\springer\SPRINGER_Books_Redelivery_08-04-2025.xlsx")
    destination = Path(r"C:\Portico-Project\python-tool-testing\Books\springer")
    try:
        created_chunks = split_xlsx(source_file=source, output_dir=destination, chunk_size=2000)
        print(f"Successfully generated {len(created_chunks)}")
    except Exception as err:
        print(f"Splitting fail: {err}")




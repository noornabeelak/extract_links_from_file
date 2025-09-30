# file: extract_links.py
from pathlib import Path
from typing import List, Set
import docx
import PyPDF2

# Set your file path here
FILE_PATH = r"N:\Projects\links from pdf\Nabeela_Resume_updated .pdf"


def extract_links_from_docx(file_path: Path) -> Set[str]:
    doc = docx.Document(file_path)
    links = set()
    for rel in doc.part.rels.values():
        if "hyperlink" in rel.reltype and rel.target_ref:
            links.add(rel.target_ref)
    return links


def extract_links_from_pdf(file_path: Path) -> Set[str]:
    links = set()
    with open(file_path, "rb") as f:
        reader = PyPDF2.PdfReader(f)
        for page in reader.pages:
            if "/Annots" in page:
                for annot in page["/Annots"]:
                    obj = annot.get_object()
                    if "/A" in obj and "/URI" in obj["/A"]:
                        links.add(obj["/A"]["/URI"])
    return links


def extract_links(file_path: str) -> List[str]:
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"{file_path} not found")

    if path.suffix.lower() == ".docx":
        return sorted(extract_links_from_docx(path))
    elif path.suffix.lower() == ".pdf":
        return sorted(extract_links_from_pdf(path))
    else:
        raise ValueError("Only .docx and .pdf are supported")


if __name__ == "__main__":
    links = extract_links(FILE_PATH)
    for link in links:
        print(link)

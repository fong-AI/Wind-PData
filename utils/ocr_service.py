#!/usr/bin/env python3
"""
LightOnOCR Service - OCR using LightOnOCR-2-1B model.
Supports PDF pages and images OCR with high accuracy.
Runs on CPU (slower) or GPU (faster).
"""
import io
import logging
from pathlib import Path
from typing import Optional, List, Union
from PIL import Image

logger = logging.getLogger(__name__)

# Lazy loading to avoid import errors if not installed
_model = None
_processor = None
_device = None
_dtype = None


def _load_model():
    """Lazy load LightOnOCR model (only when first needed)"""
    global _model, _processor, _device, _dtype

    if _model is not None:
        return _model, _processor

    import torch
    from transformers import LightOnOcrForConditionalGeneration, LightOnOcrProcessor

    # Determine device and dtype
    if torch.cuda.is_available():
        _device = "cuda"
        _dtype = torch.bfloat16
        logger.info("LightOnOCR: Using CUDA GPU")
    elif hasattr(torch.backends, 'mps') and torch.backends.mps.is_available():
        _device = "mps"
        _dtype = torch.float32
        logger.info("LightOnOCR: Using Apple MPS")
    else:
        _device = "cpu"
        _dtype = torch.float32
        logger.info("LightOnOCR: Using CPU (this will be slow)")

    print(f"Loading LightOnOCR-2-1B model on {_device}...")

    _model = LightOnOcrForConditionalGeneration.from_pretrained(
        "lightonai/LightOnOCR-2-1B",
        torch_dtype=_dtype,
        low_cpu_mem_usage=True,
    ).to(_device)

    _processor = LightOnOcrProcessor.from_pretrained("lightonai/LightOnOCR-2-1B")

    print(f"LightOnOCR model loaded successfully on {_device}")
    return _model, _processor


def ocr_image(image: Union[Image.Image, bytes, str, Path], max_new_tokens: int = 4096) -> str:
    """
    Perform OCR on a single image.

    Args:
        image: PIL Image, bytes, file path, or Path object
        max_new_tokens: Maximum tokens to generate

    Returns:
        Extracted text from the image
    """
    model, processor = _load_model()

    # Convert to PIL Image if needed
    if isinstance(image, (str, Path)):
        pil_image = Image.open(image).convert("RGB")
    elif isinstance(image, bytes):
        pil_image = Image.open(io.BytesIO(image)).convert("RGB")
    elif isinstance(image, Image.Image):
        pil_image = image.convert("RGB")
    else:
        raise ValueError(f"Unsupported image type: {type(image)}")

    # Resize if too large (LightOnOCR optimal: 1540px longest side)
    max_size = 1540
    if max(pil_image.size) > max_size:
        ratio = max_size / max(pil_image.size)
        new_size = (int(pil_image.width * ratio), int(pil_image.height * ratio))
        pil_image = pil_image.resize(new_size, Image.Resampling.LANCZOS)

    # Prepare input
    conversation = [{"role": "user", "content": [{"type": "image", "image": pil_image}]}]

    inputs = processor.apply_chat_template(
        conversation,
        add_generation_prompt=True,
        tokenize=True,
        return_dict=True,
        return_tensors="pt",
    )

    # Move to device
    inputs = {
        k: v.to(device=_device, dtype=_dtype) if v.is_floating_point() else v.to(_device)
        for k, v in inputs.items()
    }

    # Generate
    output_ids = model.generate(**inputs, max_new_tokens=max_new_tokens)
    generated_ids = output_ids[0, inputs["input_ids"].shape[1]:]
    text = processor.decode(generated_ids, skip_special_tokens=True)

    return text.strip()


def ocr_pdf(pdf_path: Union[str, Path], dpi: int = 200) -> List[str]:
    """
    Perform OCR on all pages of a PDF.

    Args:
        pdf_path: Path to PDF file
        dpi: Resolution for rendering (higher = better quality but slower)

    Returns:
        List of extracted text, one per page
    """
    import pypdfium2 as pdfium

    pdf_path = Path(pdf_path)
    if not pdf_path.exists():
        raise FileNotFoundError(f"PDF not found: {pdf_path}")

    # Open PDF
    pdf = pdfium.PdfDocument(pdf_path)
    pages_text = []

    scale = dpi / 72  # 72 is the default PDF DPI

    print(f"Processing {len(pdf)} pages from {pdf_path.name}...")

    for page_idx, page in enumerate(pdf):
        print(f"  OCR page {page_idx + 1}/{len(pdf)}...", end=" ", flush=True)

        # Render page to image
        pil_image = page.render(scale=scale).to_pil()

        # OCR the page
        text = ocr_image(pil_image)
        pages_text.append(text)

        print(f"({len(text)} chars)")

    return pages_text


def ocr_pdf_to_markdown(pdf_path: Union[str, Path], dpi: int = 200) -> str:
    """
    Perform OCR on PDF and return combined markdown.

    Args:
        pdf_path: Path to PDF file
        dpi: Resolution for rendering

    Returns:
        Combined markdown text from all pages
    """
    pages_text = ocr_pdf(pdf_path, dpi=dpi)

    # Combine with page separators
    markdown_parts = []
    for idx, text in enumerate(pages_text, 1):
        if text.strip():
            markdown_parts.append(text)
            if idx < len(pages_text):
                markdown_parts.append("\n\n---\n\n")  # Page separator

    return "".join(markdown_parts)


def ocr_images_batch(images: List[Union[Image.Image, bytes, str, Path]]) -> List[str]:
    """
    Perform OCR on multiple images.

    Args:
        images: List of images (PIL Image, bytes, or file paths)

    Returns:
        List of extracted text, one per image
    """
    results = []
    for idx, image in enumerate(images, 1):
        print(f"  OCR image {idx}/{len(images)}...", end=" ", flush=True)
        text = ocr_image(image)
        results.append(text)
        print(f"({len(text)} chars)")
    return results


# Convenience function to check if model is available
def is_available() -> bool:
    """Check if LightOnOCR dependencies are installed."""
    try:
        import torch
        from transformers import LightOnOcrForConditionalGeneration, LightOnOcrProcessor
        import pypdfium2
        return True
    except ImportError as e:
        logger.warning(f"LightOnOCR not available: {e}")
        return False


if __name__ == "__main__":
    # Test the service
    import sys

    if len(sys.argv) < 2:
        print("Usage: python lighton_ocr_service.py <image_or_pdf_path>")
        print("\nChecking dependencies...")
        if is_available():
            print("All dependencies installed!")
        else:
            print("Missing dependencies. Install with:")
            print("  pip install git+https://github.com/huggingface/transformers")
            print("  pip install pillow pypdfium2 torch")
        sys.exit(1)

    file_path = Path(sys.argv[1])

    if file_path.suffix.lower() == ".pdf":
        print(f"Processing PDF: {file_path}")
        result = ocr_pdf_to_markdown(file_path)
    else:
        print(f"Processing image: {file_path}")
        result = ocr_image(file_path)

    print("\n" + "=" * 70)
    print("OCR Result:")
    print("=" * 70)
    print(result)

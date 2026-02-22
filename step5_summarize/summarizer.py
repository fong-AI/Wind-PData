#!/usr/bin/env python3
"""
Standalone project summarizer using GPT via DeepBricks API.

Generates a 2-3 sentence summary per project based on its chunks.
Does NOT require Docker or Qdrant - works offline with JSON chunk files.

Usage:
    from step5_summarize.summarizer import ProjectSummarizer
    summarizer = ProjectSummarizer(api_key="...")
    summary = summarizer.summarize_from_chunks(project_name, chunks_text)
"""

import os
from typing import Optional

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass


SUMMARY_PROMPT = """Phân tích tài liệu dự án và tạo tóm tắt ngắn (2-3 câu).

BƯỚC 1 - XÁC ĐỊNH NGÀNH NGHỀ (CHỈ CHỌN 1):

F&B (Food & Beverage) - CHỈ khi sản phẩm chính là ĐỒ ĂN/ĐỒ UỐNG:
  ✓ Goldilocks = bánh ngọt, Trung Nguyen = cafe, La Vie/Drinkies = nước uống
  ✓ Abbott = sữa/dinh dưỡng, MMVN/Mega Market = siêu thị thực phẩm

KHÔNG PHẢI F&B (dù có chữ "siêu thị", "sản phẩm", "bán hàng"):
  ✗ BOO = thời trang → Fashion
  ✗ Viettel Store/Kangaroo = điện tử → Retail/Electronics
  ✗ Guardian/GetCare = dược phẩm → Healthcare
  ✗ Baya/Sofacompany = nội thất → Furniture
  ✗ Maxbond = vật liệu xây dựng → Construction

BƯỚC 2 - VIẾT TÓM TẮT:
- Bắt đầu bằng **[NGÀNH NGHỀ]:** (ví dụ: **F&B:**, **Fashion:**, **Healthcare:**...)
- Mô tả sản phẩm/dịch vụ chính của khách hàng
- Nền tảng công nghệ (Magento, Odoo, Shopify...)
- Tính năng chính của dự án

Tên dự án: {project}

Nội dung mẫu:
{sample_content}

Viết tóm tắt bằng tiếng Việt:"""


class ProjectSummarizer:
    """Generate project summaries using GPT via DeepBricks API."""

    def __init__(
        self,
        api_key: Optional[str] = None,
        model_name: str = "GPT-5.1",
    ):
        self.api_key = api_key or os.environ.get('DEEPBRICKS_API_KEY')
        if not self.api_key:
            raise ValueError("DEEPBRICKS_API_KEY not set")
        self.model_name = model_name

        from openai import OpenAI
        self.client = OpenAI(
            api_key=self.api_key,
            base_url="https://api.deepbricks.ai/v1/",
        )

    def summarize(self, project_name: str, sample_content: str) -> str:
        """Generate summary for a project given sample content."""
        prompt = SUMMARY_PROMPT.format(
            project=project_name,
            sample_content=sample_content[:3000],
        )

        try:
            response = self.client.chat.completions.create(
                model=self.model_name,
                messages=[{"role": "user", "content": prompt}],
                temperature=0.3,
                max_tokens=500,
            )
            return response.choices[0].message.content.strip()
        except Exception as e:
            print(f"  Warning: Summary generation failed: {e}")

        # Fallback with simpler prompt
        try:
            fallback = f"Tóm tắt ngắn gọn (2-3 câu) về dự án '{project_name}' dựa trên nội dung sau:\n{sample_content[:2000]}"
            response = self.client.chat.completions.create(
                model=self.model_name,
                messages=[{"role": "user", "content": fallback}],
                temperature=0.3,
                max_tokens=500,
            )
            return response.choices[0].message.content.strip()
        except Exception:
            return f"Dự án {project_name}"

    def summarize_from_chunks(self, project_name: str, chunks: list, num_samples: int = 5) -> str:
        """Generate summary from a list of chunk texts."""
        # Take first N chunks as sample
        samples = chunks[:num_samples]
        sample_text = "\n\n---\n\n".join(
            c[:500] if isinstance(c, str) else c.get("text", "")[:500]
            for c in samples
        )
        return self.summarize(project_name, sample_text)

# Step 2: Convert Hierarchical DOCX to Markdown with image links

import os
import time
import random
import base64

# Default model for DeepBricks GPT calls
DEFAULT_MODEL = os.getenv("DEEPBRICKS_MODEL", "GPT-5.1")
DEFAULT_VISION_MODEL = os.getenv("DEEPBRICKS_VISION_MODEL", "GPT-5.1")


def _get_openai_client():
    """Get OpenAI client configured for DeepBricks API."""
    api_key = os.environ.get('DEEPBRICKS_API_KEY')
    if not api_key:
        return None
    from openai import OpenAI
    return OpenAI(
        api_key=api_key,
        base_url="https://api.deepbricks.ai/v1/",
    )


def llm_generate(prompt, max_tokens=4096, temperature=0.0, max_retries=3, model=None):
    """Generate text using GPT via DeepBricks API with retry.

    Args:
        prompt: Text prompt string
        max_tokens: Maximum output tokens
        temperature: Sampling temperature (0.0 = deterministic)
        max_retries: Number of retries on failure
        model: Model name override (default: GPT-5.1)

    Returns:
        Generated text string, or None on failure.
    """
    client = _get_openai_client()
    if not client:
        return None

    model = model or DEFAULT_MODEL

    for attempt in range(max_retries):
        try:
            response = client.chat.completions.create(
                model=model,
                messages=[{"role": "user", "content": prompt}],
                temperature=temperature,
                max_tokens=max_tokens,
            )
            return response.choices[0].message.content.strip()
        except Exception as e:
            err_str = str(e).lower()
            if "429" in str(e) or "rate" in err_str:
                wait = (2 ** attempt) * 5 + random.uniform(0, 3)
                print(f"    Rate limited, waiting {wait:.0f}s (retry {attempt + 1}/{max_retries})...")
                time.sleep(wait)
            elif "500" in str(e) or "503" in str(e) or "server" in err_str:
                wait = (2 ** attempt) * 2 + random.uniform(0, 2)
                print(f"    Server error, waiting {wait:.0f}s (retry {attempt + 1}/{max_retries})...")
                time.sleep(wait)
            elif attempt < max_retries - 1:
                wait = (2 ** attempt) + random.uniform(0, 1)
                print(f"    Error: {str(e)[:100]}, retry {attempt + 1}/{max_retries}...")
                time.sleep(wait)
            else:
                print(f"    LLM call failed after {max_retries} retries: {e}")
                return None
    return None


def llm_vision_generate(prompt, images, max_tokens=16384, temperature=0.0,
                        max_retries=3, model=None):
    """Generate text from prompt + images using GPT Vision via DeepBricks API.

    Args:
        prompt: Text prompt string
        images: List of image bytes (PNG/JPEG)
        max_tokens: Maximum output tokens
        temperature: Sampling temperature
        max_retries: Number of retries on failure
        model: Model name override

    Returns:
        Generated text string, or None on failure.
    """
    client = _get_openai_client()
    if not client:
        return None

    model = model or DEFAULT_VISION_MODEL

    # Build content parts: text + base64 images
    content = [{"type": "text", "text": prompt}]
    for img_bytes in images:
        b64 = base64.b64encode(img_bytes).decode('utf-8')
        content.append({
            "type": "image_url",
            "image_url": {"url": f"data:image/png;base64,{b64}"}
        })

    for attempt in range(max_retries):
        try:
            response = client.chat.completions.create(
                model=model,
                messages=[{"role": "user", "content": content}],
                temperature=temperature,
                max_tokens=max_tokens,
            )
            return response.choices[0].message.content.strip()
        except Exception as e:
            err_str = str(e).lower()
            if "429" in str(e) or "rate" in err_str:
                wait = (2 ** attempt) * 5 + random.uniform(0, 3)
                print(f"    Rate limited, waiting {wait:.0f}s (retry {attempt + 1}/{max_retries})...")
                time.sleep(wait)
            elif "500" in str(e) or "503" in str(e) or "server" in err_str:
                wait = (2 ** attempt) * 2 + random.uniform(0, 2)
                print(f"    Server error, waiting {wait:.0f}s (retry {attempt + 1}/{max_retries})...")
                time.sleep(wait)
            elif attempt < max_retries - 1:
                wait = (2 ** attempt) + random.uniform(0, 1)
                print(f"    Error: {str(e)[:100]}, retry {attempt + 1}/{max_retries}...")
                time.sleep(wait)
            else:
                print(f"    Vision LLM call failed after {max_retries} retries: {e}")
                return None
    return None


# Legacy wrapper — kept for backward compatibility but now unused
def gemini_generate_with_retry(model, contents, max_retries=3, timeout=120, **kwargs):
    """DEPRECATED: Use llm_generate() or llm_vision_generate() instead.

    Kept for backward compatibility. Falls back to DeepBricks GPT.
    """
    # Extract prompt text and images from Gemini-style content
    if isinstance(contents, str):
        result = llm_generate(contents, max_retries=max_retries)
        if result is None:
            raise Exception("LLM call failed")
        # Return a mock response object with .text attribute
        class MockResponse:
            def __init__(self, text):
                self.text = text
        return MockResponse(result)
    elif isinstance(contents, list):
        prompt_parts = []
        images = []
        for part in contents:
            if isinstance(part, str):
                prompt_parts.append(part)
            elif isinstance(part, dict):
                if "data" in part:
                    images.append(part["data"])
                elif "text" in part:
                    prompt_parts.append(part["text"])
        prompt = "\n".join(prompt_parts)
        if images:
            result = llm_vision_generate(prompt, images, max_retries=max_retries)
        else:
            result = llm_generate(prompt, max_retries=max_retries)
        if result is None:
            raise Exception("LLM call failed")
        class MockResponse:
            def __init__(self, text):
                self.text = text
        return MockResponse(result)
    else:
        raise ValueError(f"Unsupported content type: {type(contents)}")

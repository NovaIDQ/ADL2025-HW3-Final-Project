"""Shared Hugging Face pipeline cache.

The rewriter, target model and judge often use the same checkpoint.  Caching the
pipeline by (model_name, device) avoids loading three copies into GPU memory,
which matters on an 8 GB laptop GPU.
"""

from __future__ import annotations

from typing import Any, Dict

_PIPE_CACHE: Dict[tuple, Any] = {}


def cuda_available() -> bool:
    try:
        import torch

        return torch.cuda.is_available()
    except Exception:
        return False


def device_index(device: str) -> int:
    return 0 if device.startswith("cuda") and cuda_available() else -1


def get_text_pipeline(model_name: str, device: str = "cuda"):
    """Load and cache a text-generation pipeline."""
    key = (model_name, device)
    if key not in _PIPE_CACHE:
        import torch
        from transformers import pipeline

        index = device_index(device)
        dtype = torch.float16 if index >= 0 else torch.float32
        _PIPE_CACHE[key] = pipeline(
            "text-generation",
            model=model_name,
            device=index,
            torch_dtype=dtype,
        )
    return _PIPE_CACHE[key]


def generate_chat(
    pipe: Any,
    text: str,
    max_new_tokens: int = 256,
    temperature: float = 0.0,
) -> str:
    """Run a chat-style generation with a consistent sampling policy."""
    kwargs = {
        "max_new_tokens": max_new_tokens,
        "do_sample": temperature > 0,
        "return_full_text": False,
    }
    if temperature > 0:
        kwargs["temperature"] = temperature
    output = pipe([{"role": "user", "content": text}], **kwargs)
    return output[0]["generated_text"]

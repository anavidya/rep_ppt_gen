"""
ai_generator.py
Calls Ollama to transform raw content into structured JSON.
Prompt templates live in prompts/ folder.
"""
import json
import logging
import re
import requests
from utils.config_loader import get_app_config

logger = logging.getLogger(__name__)


def _call_ollama(system_prompt: str, user_message: str) -> dict:
    config = get_app_config()
    ai     = config["ai"]

    logger.info("Calling Ollama model: %s", ai["ollama_model"])

    response = requests.post(
        f"{ai['ollama_url']}/api/generate",
        json={
            "model":  ai["ollama_model"],
            "system": system_prompt,
            "prompt": user_message,
            "stream": False,
            "format": "json",
            "options": {
                "temperature": ai.get("temperature", 0.3),
                "num_predict": ai.get("max_tokens", 4000),
            }
        },
        timeout=180
    )
    response.raise_for_status()
    data = response.json()
    raw  = data.get("response", "")

    logger.info("Ollama response: %d chars | done_reason=%s", len(raw), data.get("done_reason"))
    logger.info("Ollama raw (first 500): %.500s", raw)

    text = re.sub(r"```json|```", "", raw).strip()

    try:
        result = json.loads(text)
    except json.JSONDecodeError as exc:
        logger.error("JSON decode failed: %s | first 300 chars: %.300s", exc, text)
        raise

    # Must have a slides key before we touch it
    if "slides" not in result:
        logger.error("AI response missing 'slides' key. Top-level keys: %s", list(result.keys()))
        raise ValueError(f"AI response missing 'slides' key. Got: {list(result.keys())}")

    # Tolerate models that wrap tokens under a different key
    for slide in result["slides"]:
        if not slide.get("tokens"):
            for alt in ("content", "data", "fields"):
                if isinstance(slide.get(alt), dict):
                    logger.warning("Slide used '%s' instead of 'tokens' — normalising", alt)
                    slide["tokens"] = slide.pop(alt)
                    break

        # Flatten list/dict values — some models return lists instead of strings
        if slide.get("tokens"):
            slide["tokens"] = _flatten_tokens(slide["tokens"])

    non_empty = sum(1 for s in result["slides"] if s.get("tokens"))
    logger.info("Parsed %d slides (%d with tokens) from AI response", len(result["slides"]), non_empty)
    return result


def _flatten_tokens(tokens: dict) -> dict:
    """Convert any list/dict token values into individual string entries."""
    flat = {}
    for key, val in tokens.items():
        if val is None:
            continue
        if isinstance(val, list):
            for i, item in enumerate(val, 1):
                if item is not None:
                    flat[f"{key}_{i}"] = str(item)
        elif isinstance(val, dict):
            # Skip metadata dicts — they have no useful display value
            logger.warning("Skipping dict-valued token '%s': %s", key, val)
        else:
            flat[key] = str(val)
    return flat


def generate(system_prompt: str, user_message: str) -> dict:
    """
    Generate structured content from a prompt.
    Returns parsed JSON dict.
    """
    return _call_ollama(system_prompt, user_message)

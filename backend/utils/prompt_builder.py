"""
utils/prompt_builder.py
Loads prompt templates from the prompts/ folder and fills them.
Adding a new output type = add a .txt file to prompts/, no code changes.
"""
from pathlib import Path
import yaml

PROMPTS_DIR = Path(__file__).parent.parent / "prompts"


def load_prompt_template(output_type_id: str) -> str:
    """Load prompt template for an output type"""
    path = PROMPTS_DIR / f"{output_type_id}.txt"
    if not path.exists():
        # Fall back to generic presentation prompt
        path = PROMPTS_DIR / "presentation.txt"
    return path.read_text()


def build_system_prompt(
    output_type_id: str,
    audience_id: str,
    audience_description: str,
    available_slide_types: list[str],
    brand_guidelines: str,
    org_name: str,
    tone: str = "professional",
    n_slides: int = 0,
) -> str:
    """Build the full system prompt for a generation request"""
    template = load_prompt_template(output_type_id)

    return template.format(
        org_name=org_name,
        n_slides=n_slides,
        audience_id=audience_id,
        audience_description=audience_description,
        available_slide_types=", ".join(available_slide_types),
        brand_guidelines=brand_guidelines or "Follow professional standards.",
        tone=tone,
    )


def build_user_message(content: str) -> str:
    """Build the user message from raw content"""
    return f"Here is the content to transform:\n\n{content}"

"""
utils/config_loader.py
Loads YAML config files using pathlib.
All paths relative to the backend root.
"""
from pathlib import Path
import yaml
from functools import lru_cache

BACKEND_ROOT = Path(__file__).parent.parent
CONFIG_DIR   = BACKEND_ROOT / "config"


def load_yaml(filename: str) -> dict:
    """Load a YAML file from the config directory"""
    path = CONFIG_DIR / filename
    if not path.exists():
        raise FileNotFoundError(f"Config file not found: {path}")
    with path.open() as f:
        return yaml.safe_load(f) or {}


@lru_cache(maxsize=None)
def get_app_config() -> dict:
    return load_yaml("app.yml")


@lru_cache(maxsize=None)
def get_slide_types() -> dict:
    return load_yaml("slide_types.yml")


@lru_cache(maxsize=None)
def get_output_types() -> dict:
    return load_yaml("output_types.yml")


def get_brand_profiles() -> dict:
    """Brand profiles are not cached — comms team can update anytime"""
    path = CONFIG_DIR / "brand_profile.yml"
    if not path.exists():
        return {}
    with path.open() as f:
        return yaml.safe_load(f) or {}


def save_brand_profile(name: str, profile: dict):
    """Save or update a brand profile"""
    profiles = get_brand_profiles()
    profiles[name] = profile
    path = CONFIG_DIR / "brand_profile.yml"
    with path.open("w") as f:
        yaml.dump(profiles, f, default_flow_style=False)


def get_slide_type_by_id(type_id: str) -> dict | None:
    """Look up a single slide type definition"""
    types = get_slide_types()
    return next(
        (t for t in types.get("slide_types", []) if t["id"] == type_id),
        None
    )


def get_output_type_by_id(type_id: str) -> dict | None:
    """Look up a single output type definition"""
    types = get_output_types()
    return next(
        (t for t in types.get("output_types", []) if t["id"] == type_id),
        None
    )


def get_layout_rules(output_type_id: str) -> dict:
    """Get layout rules for an output type"""
    slide_config = get_slide_types()
    rules = slide_config.get("layout_rules", {})
    return rules.get(output_type_id, rules.get("presentation", {}))

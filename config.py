"""Configuration and environment management"""
import os
from pathlib import Path

try:
    from dotenv import load_dotenv
    load_dotenv()  # CWD
    script_env = Path(__file__).with_name('.env')
    if script_env.exists():
        load_dotenv(dotenv_path=script_env, override=False)
    script_env_alt = Path(__file__).with_name('Extract_V3.env')
    if script_env_alt.exists():
        load_dotenv(dotenv_path=script_env_alt, override=False)
except Exception:
    pass

# Keywords to identify relevant pages
RELEVANT_KEYWORDS = [
    "Independent Non-Executive Director",
]

# Batch processing defaults
BATCH_INPUT_DIR = os.environ.get('BATCH_INPUT_DIR', './pdfs')
BATCH_OUTPUT_DIR = os.environ.get('BATCH_OUTPUT_DIR', './output')

def get_deepseek_token() -> str:
    """Get DeepSeek API token from environment"""
    token = (os.environ.get('DEEPSEEK_API_KEY') or '').strip()
    if not token:
        raise RuntimeError(
            "DeepSeek API token not set. "
            "Set DEEPSEEK_API_KEY in your environment or .env file."
        )
    return token

def get_deepseek_model() -> str:
    """Get DeepSeek model name from environment"""
    return os.environ.get('DEEPSEEK_MODEL', 'deepseek-chat')

def get_output_dir() -> str:
    """Get output directory path"""
    return os.environ.get('OUTPUT_DIR', 'output')
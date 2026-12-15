"""Module nạp cấu hình từ configs/pipeline_config.yaml và giải quyết đường dẫn theo chế độ chạy."""

import os
from pathlib import Path
from typing import Any, Dict, Optional

import yaml

# Xác định thư mục gốc dự án dựa trên vị trí file hiện tại (src/common/config_loader.py -> root)
PROJECT_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_CONFIG_PATH = PROJECT_ROOT / "configs" / "pipeline_config.yaml"


def load_config(config_path: Optional[str] = None) -> Dict[str, Any]:
    """Đọc file cấu hình YAML và cho phép ghi đè qua biến môi trường khi chạy Docker hoặc Test."""
    path = Path(config_path) if config_path else DEFAULT_CONFIG_PATH
    with path.open("r", encoding="utf-8") as f:
        cfg: Dict[str, Any] = yaml.safe_load(f)

    # Cho phép override HDFS/Kafka qua biến môi trường (hữu ích khi kiểm thử hoặc chạy ngoài Docker)
    if os.getenv("HDFS_NAMENODE_URI"):
        cfg["hdfs"]["namenode_uri"] = os.environ["HDFS_NAMENODE_URI"]
    if os.getenv("KAFKA_BOOTSTRAP_SERVERS"):
        cfg["kafka"]["internal_bootstrap"] = os.environ["KAFKA_BOOTSTRAP_SERVERS"]

    return cfg


def resolve_execution_mode(mode: Optional[str] = None) -> str:
    """Xác định chế độ chạy: 'docker' (HDFS + Kafka) hoặc 'local' (trên ổ đĩa Windows/Linux)."""
    if mode:
        return mode.lower().strip()
    env_mode = os.getenv("EXECUTION_MODE", "local").lower().strip()
    return env_mode if env_mode in ("docker", "local") else "local"


def resolve_storage_paths(cfg: Dict[str, Any], mode: Optional[str] = None) -> Dict[str, str]:
    """
    Trả về dictionary đường dẫn của 5 tầng lưu trữ:
    raw, clean, quarantine, serving, checkpoints.
    - Ở Docker mode: dùng URI HDFS (hdfs://namenode:9000/cs330/project22/<layer>).
    - Ở Local mode: dùng thư mục nội bộ <project_root>/data_lake/<layer>.
    """
    active_mode = resolve_execution_mode(mode)
    layers = cfg["hdfs"]["layers"]

    if active_mode == "docker":
        namenode_uri = cfg["hdfs"]["namenode_uri"].rstrip("/")
        base_path = cfg["hdfs"]["base_path"].strip("/")
        prefix = f"{namenode_uri}/{base_path}"
        return {name: f"{prefix}/{folder}" for name, folder in layers.items()}

    local_base = PROJECT_ROOT / cfg["local_fallback"]["base_path"]
    return {
        name: str((local_base / folder).resolve()).replace("\\", "/")
        for name, folder in layers.items()
    }

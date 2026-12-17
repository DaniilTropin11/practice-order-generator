import json
from copy import deepcopy
from pathlib import Path


DEFAULT_PERSONNEL = {
    "initiator_name": "[Укажите ФИО инициатора]",
    "initiator_title": "[Укажите должность и подразделение]",
    "rector_name": "[Укажите ФИО ректора]",
    "prorector_youth_name": "[Укажите ФИО проректора]",
    "faculty_names": {
        "trade": "[Укажите ФИО ответственного лица]",
        "econ": "[Укажите ФИО ответственного лица]",
        "law": "[Укажите ФИО ответственного лица]",
    },
}


def load_personnel():
    """Load institution-specific names from an ignored local configuration file."""
    settings = deepcopy(DEFAULT_PERSONNEL)
    config_path = Path(__file__).with_name("personnel.local.json")
    try:
        with config_path.open("r", encoding="utf-8") as source:
            local_settings = json.load(source)
    except (OSError, json.JSONDecodeError):
        return settings

    for key in ("initiator_name", "initiator_title", "rector_name", "prorector_youth_name"):
        value = local_settings.get(key)
        if isinstance(value, str) and value.strip():
            settings[key] = value.strip()
    local_faculty_names = local_settings.get("faculty_names", {})
    if isinstance(local_faculty_names, dict):
        for key in settings["faculty_names"]:
            value = local_faculty_names.get(key)
            if isinstance(value, str) and value.strip():
                settings["faculty_names"][key] = value.strip()
    return settings

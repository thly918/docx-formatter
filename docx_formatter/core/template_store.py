"""Local filesystem persistence for uploaded templates and their TemplateProfiles."""

from __future__ import annotations

import json
import shutil
from pathlib import Path
from typing import List, Optional

from .schema import TemplateProfile
from .template_profiler import profile_template


class TemplateStore:
    """Manage locally saved Word templates under `<base_dir>/templates/`."""

    def __init__(self, base_dir: Optional[str | Path] = None) -> None:
        if base_dir is None:
            base_dir = Path.home() / ".docx_formatter"
        self.base_dir = Path(base_dir)
        self.templates_dir = self.base_dir / "templates"
        self.templates_dir.mkdir(parents=True, exist_ok=True)

    def add_template(self, docx_path: str | Path, name: Optional[str] = None) -> TemplateProfile:
        src = Path(docx_path).resolve()
        if not src.is_file():
            raise FileNotFoundError(f"Template file not found: {src}")

        profile = profile_template(str(src), name=name)
        tdir = self.templates_dir / profile.template_id
        tdir.mkdir(parents=True, exist_ok=True)
        stored_docx = tdir / "template.docx"
        shutil.copy2(src, stored_docx)
        profile.source_path = str(stored_docx)

        profile_file = tdir / "profile.json"
        profile_file.write_text(
            json.dumps(profile.to_dict(), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        return profile

    def list_templates(self) -> List[TemplateProfile]:
        result: List[TemplateProfile] = []
        if not self.templates_dir.is_dir():
            return result
        for tdir in sorted(self.templates_dir.iterdir()):
            pfile = tdir / "profile.json"
            if pfile.is_file():
                try:
                    data = json.loads(pfile.read_text(encoding="utf-8"))
                    result.append(TemplateProfile.from_dict(data))
                except Exception:
                    continue
        result.sort(key=lambda p: p.created_at, reverse=True)
        return result

    def get_template(self, template_id: str) -> Optional[TemplateProfile]:
        pfile = self.templates_dir / template_id / "profile.json"
        if not pfile.is_file():
            return None
        data = json.loads(pfile.read_text(encoding="utf-8"))
        return TemplateProfile.from_dict(data)

    def delete_template(self, template_id: str) -> bool:
        tdir = self.templates_dir / template_id
        if tdir.is_dir():
            shutil.rmtree(tdir)
            return True
        return False

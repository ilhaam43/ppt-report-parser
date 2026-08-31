from __future__ import annotations

import os
import tempfile
from pathlib import Path


ROOT_DIR = Path(__file__).resolve().parent.parent


class Settings:
    app_name = "MSCO-FE PPT Report API"
    app_version = "1.1.0"
    api_key = os.getenv("PPT_API_KEY", "")
    weekly_template_path = Path(
        os.getenv(
            "PPT_WEEKLY_TEMPLATE_PATH",
            os.getenv(
                "PPT_TEMPLATE_PATH",
                str(ROOT_DIR / "templates" / "TEMPLATE_FE_Weekly_Performance_Report.pptx"),
            ),
        )
    ).resolve()
    monthly_template_path = Path(
        os.getenv(
            "PPT_MONTHLY_TEMPLATE_PATH",
            str(ROOT_DIR / "templates" / "TEMPLATE_FE_Monthly_Performance_Report.pptx"),
        )
    ).resolve()
    # Alias lama dipertahankan agar deployment Weekly versi 1.0 tetap kompatibel.
    template_path = weekly_template_path
    max_request_size_mb = int(os.getenv("MAX_REQUEST_SIZE_MB", "30"))
    max_asset_size_mb = int(os.getenv("MAX_ASSET_SIZE_MB", "10"))
    temp_directory = Path(
        os.getenv("PPT_TEMP_DIRECTORY", str(Path(tempfile.gettempdir()) / "msco-fe-ppt-api"))
    ).resolve()


settings = Settings()

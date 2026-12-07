# Third-Party Notices

ExcelGuard is licensed under the MIT License (see `LICENSE`).
It relies on the following open-source libraries and runtimes, each distributed under its own license:

- **Python Standard Library** (`zipfile`, `xml.etree.ElementTree`, `tkinter`, `hashlib`, `json`, `threading`, `tempfile`, etc.) — Python Software Foundation License (PSF-2.0)
- **openpyxl** (`>=3.1.5`) — MIT License — <https://openpyxl.readthedocs.io/>
- **pywin32** (`>=308`, Windows only) — Python Software Foundation License (PSF) — <https://github.com/mhammond/pywin32>

- **pypdf** (`>=5.0.0`) — BSD-3-Clause. [pypdf license](https://github.com/py-pdf/pypdf/blob/main/LICENSE)
- **excel-mcp-server** (`2.3.8`, optional `pivot` extra) — MIT, copyright © 2025–2026 Haris Musa. ExcelGuard calls its deterministic native PivotTable API from Python. The dependency distribution includes the upstream copyright and license. [Pinned upstream MIT license](https://github.com/haris-musa/excel-mcp-server/blob/5e144247e911fc242254559619e1bfce81d0ea58/LICENSE)

Development and test dependencies (not required at runtime unless running tests/linting):

- **pytest** (`>=8.3.0`) — MIT License — <https://github.com/pytest-dev/pytest>
- **ruff** (`>=0.8.0`) — MIT License — <https://github.com/astral-sh/ruff>
- **Pillow** (`>=10.4.0`) — HPND / MIT-CMU License — <https://github.com/python-pillow/Pillow>

### Desktop and online extras

- **PySide6 Essentials** and **Shiboken6** (Qt for Python) are available under LGPL-3.0-only, GPL-2.0-only, or GPL-3.0-only via upstream wheels. Those distributions provide their own license files. [PySide6 Essentials](https://pypi.org/project/PySide6-Essentials/) · [Qt for Python licensing](https://doc.qt.io/qtforpython-6/commercial/index.html)
- **Groq** (Apache-2.0), **HTTPX** (BSD-3-Clause), and **jsonschema** (MIT) are installed separately via the optional online extra. [Groq](https://pypi.org/project/groq/) · [HTTPX](https://github.com/encode/httpx/blob/master/LICENSE.md) · [jsonschema](https://pypi.org/project/jsonschema/)
- **Feather** and **Lucide** icon paths appear in the desktop UI and its screenshots. Both notices are included. [Feather MIT](licenses/feather-LICENSE.txt) · [Lucide ISC and Feather MIT](licenses/lucide-LICENSE.txt)

Microsoft Excel is separately licensed. The source distribution leaves Qt, Python, Excel, models, and model runtimes to their respective distributors.

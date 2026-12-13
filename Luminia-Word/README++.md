# Luminia Word — README++

## Project Information

| Property | Information |
|---|---|
| Project | Luminia Word |
| Developer | Systin Technologies |
| Version | 3.1 |
| Language | Python |
| GUI Framework | Tkinter / ttk |
| Licence | MIT |
| Package formats | DEB, RPM |

## Project Purpose

Luminia Word aims to provide a straightforward desktop word processor for everyday document creation.

The project focuses on usability, document formatting, and cross-distribution Linux packaging.

## Architecture

Luminia Word uses Python and Tkinter for its graphical interface.

PyInstaller is used to package the Python application into a standalone Linux executable.

Linux distribution packages are produced separately:

- Debian packages using dpkg-deb.
- RPM packages using rpmbuild.

## Development

### Source Code

The main application source is written in Python.

### Building on Linux

Install the required build tools and Python dependencies.

Example:

```bash
pip install pyinstaller pillow matplotlib python-docx reportlab
```

Build:

```bash
pyinstaller --clean --onedir --name LuminiaWord luminia_word_original.py
```

The resulting executable and supporting files are placed inside:

```text
dist/LuminiaWord/
```

### Debian Packaging

The application can be packaged into a `.deb` file using `dpkg-deb`.

### RPM Packaging

The application can be packaged into an `.rpm` file using `rpmbuild`.

## Contributions

Contributions, bug reports, suggestions, and improvements are welcome.

Please ensure that submitted contributions:

- Follow the project's coding conventions.
- Do not include confidential information.
- Respect third-party licences.
- Include relevant documentation when necessary.

## Licence

Luminia Word is distributed under the MIT Licence.

See the LICENSE file for complete terms.

## Credits

Developed by Systin Technologies.

Copyright © 2026 Systin Technologies.
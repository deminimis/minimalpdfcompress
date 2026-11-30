import logging
import shutil
import subprocess
import sys
from pathlib import Path

import pikepdf

from constants import ProcessingError, ToolNotFound

logger = logging.getLogger(__name__)


def resource_path(relative_path):
    try:
        base_path = Path(sys._MEIPASS)
    except AttributeError:
        base_path = Path(__file__).parent
    return base_path / relative_path


def find_executable(name, tool_name):
    exe_name = f"{name}.exe" if sys.platform == "win32" else name
    local_bin_path = resource_path("bin") / exe_name
    if local_bin_path.exists():
        return str(local_bin_path)
    if shutil.which(exe_name):
        return exe_name
    raise ToolNotFound(
        f"Bundled '{tool_name}' ({exe_name}) not found and not in system PATH."
    )


def find_ghostscript():
    return find_executable(
        "gswin64c" if sys.platform == "win32" else "gs", "Ghostscript"
    )


def find_cpdf():
    return find_executable("cpdf", "cpdf")


def find_ect():
    return find_executable("ect", "ECT")


def format_size(size_bytes, decimals=1):
    abs_size = abs(size_bytes)
    if abs_size > 1024 * 1024:
        return f"{size_bytes / (1024 * 1024):.{decimals}f} MB"
    if abs_size > 1024:
        return f"{size_bytes / 1024:.{decimals}f} KB"
    return f"{size_bytes} bytes" if abs_size != 1 else f"{size_bytes} byte"


def get_pdf_metadata(file_path):
    try:
        p = Path(file_path)
        size_str = format_size(p.stat().st_size, decimals=1)

        with pikepdf.open(p) as pdf:
            page_count = len(pdf.pages)

        return {"name": p.name, "pages": page_count, "size": size_str}
    except (OSError, ValueError, pikepdf.PdfError) as e:
        logger.warning(f"Could not get metadata for {file_path}: {e}")
        return {"name": Path(file_path).name, "pages": "N/A", "size": "N/A"}


def run_command(command, check=True, timeout=1800):
    use_shell = isinstance(command, str)
    logger.info(f"Executing command: {command}")

    try:
        kwargs = {
            "stdin": subprocess.DEVNULL,
            "capture_output": True,
            "text": True,
            "encoding": "utf-8",
            "errors": "ignore",
            "shell": use_shell,
            "timeout": timeout,
        }

        if sys.platform == "win32":
            kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW

        result = subprocess.run(command, check=check, **kwargs)

        if result.stdout and result.stdout.strip():
            logger.info(f"Command stdout: {result.stdout.strip()}")

        if result.stderr:
            stderr_text = result.stderr.strip()
            if "wmic.exe" in stderr_text and "Failed to retrieve time" in stderr_text or "not permitted in PDF/A-2, overprint mode not set" in stderr_text:
                pass
            elif (
                "invalid xref" in stderr_text.lower()
                or "repaired" in stderr_text.lower()
            ):
                logger.info(f"Ignoring recoverable warning: {stderr_text}")
            elif "warning" not in stderr_text.lower():
                logger.warning(f"Command stderr: {stderr_text}")

        logger.info(f"Command completed with return code {result.returncode}.")
        return result

    except subprocess.TimeoutExpired as e:
        tool_name = command if use_shell else command[0]
        logger.error(
            f"Command timed out after {timeout} seconds: {tool_name}\n"
            f"STDOUT: {e.stdout}\nSTDERR: {e.stderr}"
        )
        raise ProcessingError(
            f"External tool timed out after {timeout // 60} minutes: "
            f"{Path(tool_name).name}"
        )

    except subprocess.CalledProcessError as e:
        logger.error(f"Command failed.\nSTDOUT: {e.stdout}\nSTDERR: {e.stderr}")
        raise ProcessingError(
            f"Tool failed: {e.stderr.strip() if e.stderr else 'Unknown Error'}"
        )

    except FileNotFoundError as e:
        logger.error(f"Command not found: {command if use_shell else command[0]}")
        raise ProcessingError(f"Command not found: {e}.")

    except Exception as e:
        logger.exception("Unexpected error running command")
        raise ProcessingError(str(e))

import subprocess
import sys


def shutdown_windows() -> None:
    subprocess.run(["shutdown", "/s", "/t", "0"], check=True)


def restart_windows() -> None:
    subprocess.run(["shutdown", "/r", "/t", "0"], check=True)


def sleep_windows() -> None:
    """Hibernates instead if hibernation is enabled; `powercfg /h off` (as admin) prevents that."""
    subprocess.run(
        ["rundll32.exe", "powrprof.dll,SetSuspendState", "0,1,0"],
        check=True,
    )

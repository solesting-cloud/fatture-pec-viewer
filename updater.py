import os
import shutil
import subprocess
import sys
import time


def wait_for_pid_exit(pid: int, timeout: float = 15.0):
    if pid <= 0:
        return
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            # On Windows, tasklist /FI "PID eq <pid>" checks if process is alive
            out = subprocess.check_output(
                ["tasklist", "/FI", f"PID eq {pid}", "/NH"],
                creationflags=subprocess.CREATE_NO_WINDOW,
                text=True,
                stderr=subprocess.DEVNULL,
            )
            if str(pid) not in out:
                return
        except Exception:
            return
        time.sleep(0.3)


def main():
    # Usage: FattureUpdater.exe <parent_pid> <target_exe> <source_exe>
    if len(sys.argv) < 4:
        return
    try:
        parent_pid = int(sys.argv[1])
    except ValueError:
        parent_pid = 0
    target_exe = sys.argv[2]
    source_exe = sys.argv[3]

    wait_for_pid_exit(parent_pid, timeout=15.0)
    time.sleep(0.8)

    target_dir = os.path.dirname(os.path.abspath(target_exe))
    old_backup = os.path.join(target_dir, "FatturePECViewer_old.exe")

    if os.path.abspath(source_exe) != os.path.abspath(target_exe) and os.path.exists(source_exe):
        replaced = False
        for attempt in range(10):
            try:
                if os.path.exists(old_backup):
                    try:
                        os.remove(old_backup)
                    except OSError:
                        pass
                if os.path.exists(target_exe):
                    try:
                        os.replace(source_exe, target_exe)
                        replaced = True
                        break
                    except PermissionError:
                        # Fallback: rename locked target_exe out of the way, then copy source_exe
                        os.rename(target_exe, old_backup)
                        shutil.copy2(source_exe, target_exe)
                        try:
                            os.remove(source_exe)
                        except OSError:
                            pass
                        replaced = True
                        break
                else:
                    shutil.copy2(source_exe, target_exe)
                    try:
                        os.remove(source_exe)
                    except OSError:
                        pass
                    replaced = True
                    break
            except Exception:
                time.sleep(0.6)

    # Relaunch updated target_exe
    if os.path.exists(target_exe):
        try:
            subprocess.Popen(
                [target_exe],
                cwd=target_dir,
                creationflags=subprocess.CREATE_NEW_PROCESS_GROUP | subprocess.DETACHED_PROCESS,
            )
        except Exception:
            pass


if __name__ == "__main__":
    main()

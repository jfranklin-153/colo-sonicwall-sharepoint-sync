"""
Upload new SonicWall CSV logs to SharePoint, once each.

Usage:
    python main-app.py --dry-run    show what would be uploaded, change nothing
    python main-app.py              upload files that are not in SharePoint yet

Changes from the previous version:
  * A file is skipped when it was already uploaded and has not changed. The old
    version uploaded every CSV on every run, and SharePoint kept each copy as a
    new version.
  * The Monday move into "Week ..." folders is removed. It treated files as
    folders, created empty folders named after the CSV files, and could delete
    the originals. Logs now stay in SHAREPOINT_SUBDIRECTORY.
  * Only one copy of this script can run at a time.

The existing .env file works unchanged. Optional new settings:
    UPLOAD_STATE_FILE      default: upload-state.json beside this script
    MIN_FILE_AGE_SECONDS   default: 120 (skips files still being written)
"""
import argparse
import fcntl
import json
import os
import sys
import time

from dotenv import load_dotenv
from office365.graph_client import GraphClient

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
load_dotenv(override=True)

SHAREPOINT_APPLICATION_ID = os.getenv("SHAREPOINT_APPLICATION_ID")
SHAREPOINT_CLIENT_SECRET = os.getenv("SHAREPOINT_CLIENT_SECRET")
SHAREPOINT_TENANT_ID = os.getenv("SHAREPOINT_TENANT_ID")
SHAREPOINT_ROOT_URL = os.getenv("SHAREPOINT_ROOT_URL")
SHAREPOINT_SITE_NAME = os.getenv("SHAREPOINT_SITE_NAME")
SHAREPOINT_SUBDIRECTORY = os.getenv("SHAREPOINT_SUBDIRECTORY")
LOCAL_UPLOAD_DIRECTORY = os.getenv("LOCAL_UPLOAD_DIRECTORY")
UPLOAD_SPEED_LIMIT_KBPS = int(os.getenv("UPLOAD_SPEED_LIMIT_KBPS", "100"))
MIN_FILE_AGE_SECONDS = int(os.getenv("MIN_FILE_AGE_SECONDS", "120"))
STATE_FILE = os.getenv(
    "UPLOAD_STATE_FILE", os.path.join(SCRIPT_DIR, "upload-state.json"))
LOCK_FILE = os.path.join(SCRIPT_DIR, "upload.lock")


def load_state():
    """Return {file name: [size, modified time]} for files already uploaded."""
    try:
        with open(STATE_FILE) as f:
            return json.load(f)
    except FileNotFoundError:
        return {}


def save_state(state):
    # Write then rename, so an interrupted run cannot leave a damaged file.
    temp_file = STATE_FILE + ".tmp"
    with open(temp_file, "w") as f:
        json.dump(state, f)
    os.replace(temp_file, STATE_FILE)


def find_changed_files(state):
    """Return [(name, path, fingerprint)] for files not recorded in state."""
    changed = []
    newest_allowed = time.time() - MIN_FILE_AGE_SECONDS
    for name in sorted(os.listdir(LOCAL_UPLOAD_DIRECTORY)):
        path = os.path.join(LOCAL_UPLOAD_DIRECTORY, name)
        if not name.endswith(".csv") or not os.path.isfile(path):
            continue
        info = os.stat(path)
        if info.st_mtime > newest_allowed:
            continue  # may still be uploading from the firewall
        fingerprint = [info.st_size, int(info.st_mtime)]
        if state.get(name) != fingerprint:
            changed.append((name, path, fingerprint))
    return changed


def connect_to_folder():
    client = GraphClient(tenant=SHAREPOINT_TENANT_ID).with_client_secret(
        SHAREPOINT_APPLICATION_ID, SHAREPOINT_CLIENT_SECRET)
    site_url = "{}/sites/{}".format(SHAREPOINT_ROOT_URL, SHAREPOINT_SITE_NAME)
    site = client.sites.get_by_url(site_url).get().execute_query()
    return site.drive.root.get_by_path(
        SHAREPOINT_SUBDIRECTORY).get().execute_query()


def list_remote_sizes(folder):
    """Return {file name: size} for every item in the folder, all pages."""
    items = folder.children.get_all(page_size=200).execute_query()
    return {item.name: item.properties.get("size") for item in items}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--dry-run", action="store_true",
                        help="show what would be uploaded, change nothing")
    dry_run = parser.parse_args().dry_run

    lock = open(LOCK_FILE, "w")
    try:
        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        print("Another run is still in progress. Exiting.")
        return 0

    state = load_state()
    changed = find_changed_files(state)
    if not changed:
        print("No new files.")
        return 0

    # If this listing fails, the script stops here and uploads nothing.
    folder = connect_to_folder()
    remote_sizes = list_remote_sizes(folder)
    print("{} files in SharePoint, {} local files to check.".format(
        len(remote_sizes), len(changed)))

    to_upload = []
    for name, path, fingerprint in changed:
        if remote_sizes.get(name) == fingerprint[0]:
            state[name] = fingerprint  # already there, so just record it
        else:
            to_upload.append((name, path, fingerprint))
    print("{} already in SharePoint, {} to upload.".format(
        len(changed) - len(to_upload), len(to_upload)))

    if dry_run:
        for name, _, fingerprint in to_upload:
            print("Would upload {} ({} bytes)".format(name, fingerprint[0]))
        return 0
    save_state(state)

    failed = 0
    for name, path, fingerprint in to_upload:
        try:
            with open(path, "rb") as f:
                folder.upload(name, f.read()).execute_query()
        except Exception as e:
            failed += 1
            print("FAILED {}: {}".format(name, e))
            continue
        state[name] = fingerprint
        save_state(state)
        print("Uploaded {}".format(name))
        # Pause so the average speed stays under the limit.
        time.sleep(fingerprint[0] / (UPLOAD_SPEED_LIMIT_KBPS * 1024.0))

    print("Done. {} uploaded, {} failed.".format(
        len(to_upload) - failed, failed))
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())

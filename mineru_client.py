"""
MinerU client.


extract(pdf_path) -> {
    "middle":       dict | None,     # parsed *middle.json
    "content_list": list | None,     # parsed *content_list.json
    "images":       {basename: bytes},   # images shipped in the ZIP (if any)
    "output_dir":   str | None,      # where the raw ZIP contents were saved
}
"""
from curses import raw
import io
import json
import time
import zipfile
from pathlib import Path
from urllib.parse import urljoin


import requests


from config import (
    MINERU_API_URL,
    MINERU_API_MODE,
    MINERU_TIER,
    MINERU_FORCE_OCR,
    MINERU_POLL_INTERVAL,
    MINERU_TIMEOUT,
    MINERU_REQUEST_TIMEOUT,
    MINERU_BYPASS_PROXY,
    MINERU_SAVE_OUTPUT,
    MINERU_OUTPUT_DIR,
)


IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif")


def outline(obj, depth=0, max_depth=5, key="root"):
    print("Entered Outline function")
    pad = " " * depth
    if isinstance(obj,dict):
        print(f"dict keys = {list(obj.keys())[:20]}")
        if depth < max_depth:
            for k,v in list(obj.items())[:10]:
                outline(v,depth+1,max_depth,k)
    elif isinstance(obj,list):
        print(f"list len={len(obj)}")
        if obj and depth < max_depth:
            outline(obj[0], depth+1, max_depth, key+"[0]")
    else:
        print(f"{pad}{key} : {type(obj).__name__}")

def _find_layout(obj, found, depth=0):
    """
    Look for MinerU's layout JSON anywhere inside a parsed JSON document:
      * middle json   -> dict with a "pdf_info" list
      * content list  -> list of dicts carrying "page_idx"
    Also looks inside JSON that is stored as a string value
    (e.g. {"results": {"file": {"middle_json": "{...}"}}}).
    """
    if depth > 8:
        return
    if isinstance(obj, str):
        text = obj.lstrip()
        if text[:1] in ("{", "[") and len(text) > 2:
            try:
                obj = json.loads(text)
            except ValueError:
                return
        else:
            return
    if isinstance(obj, dict):
        if isinstance(obj.get("pdf_info"), list):
            found.setdefault("middle", obj)
            return
        for value in obj.values():
            _find_layout(value, found, depth + 1)
    elif isinstance(obj, list):
        head = obj[:5]
        if head and all(isinstance(i, dict) for i in head) and any("page_idx" in i for i in head):
            found.setdefault("content_list", obj)
            return
        for value in obj[:200]:
            _find_layout(value, found, depth + 1)




class MinerUClient:
    def __init__(self, base_url=MINERU_API_URL, mode=MINERU_API_MODE):
        self.base_url = base_url.rstrip("/")
        self.mode = mode
        self.session = requests.Session()
        if MINERU_BYPASS_PROXY:
            self.session.trust_env = False   # don't send internal calls via corporate proxy


    # ------------------------------------------------------------------ helpers
    @staticmethod
    def _check(resp, what):
        if not resp.ok:
            raise RuntimeError(
                f"MinerU {what} failed: HTTP {resp.status_code}\n{resp.text[:2000]}"
            )


    def _resolve_url(self, url):
        if url.startswith(("http://", "https://")):
            return url
        return urljoin(self.base_url + "/", url.lstrip("/"))


    @property
    def _ocr_mode(self):
        return "ocr" if MINERU_FORCE_OCR else "auto"


    # --------------------------------------------------------------- public API
    def extract(self, pdf_path):
        path = Path(pdf_path)
        if not path.exists():
            raise FileNotFoundError(path)
        if path.suffix.lower() != ".pdf":
            raise ValueError("Only PDF files are supported.")


        print(f"MinerU ({self.mode} mode) -> {self.base_url}")
        if self.mode == "file_parse":
            payload = self._run_file_parse(path)
        else:
            payload = self._run_tasks(path)


        return self._unpack(payload, path)


    # ------------------------------------------------------- tasks API (default)
    def _run_tasks(self, path):
        # 1. create task
        print("Mineru file size", path.stat().st_size)
        create = self.session.post(
            f"{self.base_url}/v1/tasks",
            json={
                "tier": MINERU_TIER,
                "ocr_mode": self._ocr_mode,
                "output_formats": ["default"],
                "files": [{"file_name": path.name, "bytes": path.stat().st_size}],
            },
            headers={"Accept": "application/json"},
            timeout=MINERU_REQUEST_TIMEOUT,
        )
        print("Connection establishing with Mineru")
        self._check(create, "create task")
        info = create.json()
        task_id = info["task_id"]
        file_node = info["files"][0]
        file_id = file_node["file_id"]
        status = file_node["status"]
        print("MinerU task:", task_id, "status", status)


        # 2. upload binary
        upload = file_node.get("upload") or {}
        upload_url = self._resolve_url(
            upload.get("url") or f"/v1/tasks/{task_id}/uploads/{file_id}"
        )
        headers = {"Content-Type": "application/octet-stream"}
        if isinstance(upload.get("headers"), dict):
            headers.update(upload["headers"])
        with path.open("rb") as fh:
            up = self.session.put(upload_url, data=fh, headers=headers, timeout=300)
        print("Upload of file operation is completed")
        self._check(up, "upload")
        

        # 3. poll
        deadline = time.monotonic() + MINERU_TIMEOUT
        result_url = None
        last_status = None
        while time.monotonic() < deadline:
            time.sleep(MINERU_POLL_INTERVAL)
            poll = self.session.get(
                f"{self.base_url}/v1/tasks/{task_id}",
                headers={"Accept": "application/json"},
                timeout=MINERU_REQUEST_TIMEOUT,
            )
            self._check(poll, "poll")
            node = poll.json()["files"][0]
            status = str(node.get("status", "")).lower()
            if status != last_status:
                print("MinerU status:", status)
                last_status = status

            print("Node_data",node)
            if status in ("completed", "done", "success"):
                raw = node.get("result_url") or ""
                result_url = (
                    self._resolve_url(raw)
                    if raw
                    else f"{self.base_url}/v1/files/{file_id}/content"
                )
                break
            if status in ("failed", "error", "canceled", "cancelled"):
                raise RuntimeError(f"MinerU parsing failed: {node.get('error') or node}")


        if not result_url:
            raise TimeoutError(f"Timed out waiting for MinerU task {task_id}")


        # 4. download
        dl = self.session.get(result_url, timeout=300)
        self._check(dl, "download")
        print(f"MinerU result: GET {result_url} -> {len(dl.content)} bytes, "
              f"content-type={dl.headers.get('Content-Type')}")
        if not dl.content:
            raise RuntimeError("MinerU returned an empty response body.")
        return dl.content


    # -------------------------------------------------------- file_parse API
    def _run_file_parse(self, path):
        data = [
            ("tier", MINERU_TIER),
            ("ocr_mode", self._ocr_mode),
            ("output_formats", "default"),
            ("wait_timeout", str(MINERU_TIMEOUT)),
        ]
        with path.open("rb") as fh:
            resp = self.session.post(
                f"{self.base_url}/v1/file_parse",
                data=data,
                files={"file": (path.name, fh, "application/pdf")},
                timeout=MINERU_TIMEOUT + 120,
            )
        self._check(resp, "file_parse")


        if resp.status_code == 200:
            return resp.content
        if resp.status_code != 202:
            raise RuntimeError(f"Unexpected MinerU response: {resp.status_code}")


        request_id = resp.json()["request_id"]
        print("MinerU request:", request_id)
        deadline = time.monotonic() + MINERU_TIMEOUT
        while time.monotonic() < deadline:
            poll = self.session.get(
                f"{self.base_url}/v1/file_parse/{request_id}",
                timeout=MINERU_REQUEST_TIMEOUT,
            )
            self._check(poll, "poll")
            state = str(poll.json().get("status", "")).lower()
            if state in ("completed", "done", "success"):
                dl = self.session.get(
                    f"{self.base_url}/v1/file_parse/{request_id}/result", timeout=300
                )
                self._check(dl, "download")
                return dl.content
            if state in ("failed", "error", "cancelled", "canceled"):
                raise RuntimeError(f"MinerU extraction failed: {poll.text[:2000]}")
            time.sleep(MINERU_POLL_INTERVAL)
        raise TimeoutError("MinerU extraction timed out.")


    # --------------------------------------------------------------- unpacking(takes binary response from _run_tasks)

    def _unpack(self, payload, pdf_path):

        print("Entered Unpack function")

        result = {
            "middle": None,
            "content_list": None,
            "images": {},
            "output_dir": None,
            "layout_struct": None
        }

        seen = []
        unknown_json = []

        out = Path(MINERU_OUTPUT_DIR) / pdf_path.stem

        if MINERU_SAVE_OUTPUT:
            out.mkdir(parents=True, exist_ok=True)

            print("Payload signature:", payload[:2])

            if payload[:2] == b"PK":
                zip_path = out / "mineru_response.zip"
                zip_path.write_bytes(payload)
                print(f"MinerU original ZIP saved: {zip_path}")

        # ------------------------------------------------
        # Classify JSON files received from MinerU
        # ------------------------------------------------

        def classify(name, raw):

            try:
                data = json.loads(raw.decode("utf-8-sig"))

            except (UnicodeDecodeError, json.JSONDecodeError) as error:
                print(f"Unable to decode JSON: {name} - {error}")
                unknown_json.append(name)
                return

            print(f"\nProcessing JSON: {name}")
            print("JSON type:", type(data).__name__)

            if not isinstance(data, dict):
                unknown_json.append(name)
                return

            print("JSON keys:", list(data.keys()))

            pages = data.get("pages")

            # New MinerU pages -> blocks structure
            if (
                isinstance(pages, list)
                and pages
                and isinstance(pages[0], dict)
                and "blocks" in pages[0]
            ):

                filename = Path(name).name.lower()

                if filename == "middle_json.json":
                    result["middle"] = data
                    print("Stored middle_json.json in result['middle']")

                elif filename == "structured_content.json":
                    result["layout_struct"] = data
                    print("Stored structured_content.json in result['layout_struct']")

                else:
                    unknown_json.append(name)

                return

            # Older MinerU JSON structure
            found = {}
            _find_layout(data, found)

            if "middle" in found and result["middle"] is None:
                result["middle"] = found["middle"]

            if "content_list" in found and result["content_list"] is None:
                result["content_list"] = found["content_list"]

            if not found:
                unknown_json.append(name)

        # ------------------------------------------------
        # Read MinerU ZIP response
        # ------------------------------------------------

        if payload[:2] == b"PK":

            with zipfile.ZipFile(io.BytesIO(payload)) as zf:

                for name in zf.namelist():

                    if name.endswith("/"):
                        continue

                    seen.append(name)
                    low = name.lower()

                    if low.endswith(".json"):

                        classify(name, zf.read(name))

                    elif low.endswith(IMAGE_EXTS):

                        result["images"][Path(name).name] = zf.read(name)

                if MINERU_SAVE_OUTPUT:

                    self._safe_extract(zf, out)

                    result["output_dir"] = str(out)

                    print(f"MinerU extracted files saved at: {out}")

            print(f"MinerU ZIP contains {len(seen)} files: {seen[:25]}")

        else:

            classify("<response body>", payload)

            print(f"MinerU returned a non-ZIP body ({len(payload)} bytes)")

        # ------------------------------------------------
        # Validate extracted result
        # ------------------------------------------------

        if (
            result["middle"] is None
            and result["content_list"] is None
            and result["layout_struct"] is None
        ):

            dump = Path(MINERU_OUTPUT_DIR) / "_last_unrecognised_response.bin"

            try:
                dump.parent.mkdir(parents=True, exist_ok=True)
                dump.write_bytes(payload)

            except OSError:
                dump = None

            if payload[:5] == b"%PDF-":
                seen = seen or [
                    "<the response IS a PDF - the server sent the original file back, not parsed output>"
                ]

            raise RuntimeError(
                "MinerU finished but its result has no recognized JSON.\n"
                f"  files in result : {seen or 'not a ZIP'}\n"
                f"  unrecognised json: {unknown_json}\n"
                f"  first bytes     : {payload[:200]!r}\n"
                f"  raw response saved to: {dump}\n"
            )

        print("\n========== FINAL MINERU RESULT ==========")

        print("Middle available:", result["middle"] is not None)
        print("Structured content available:", result["layout_struct"] is not None)
        print("Content list available:", result["content_list"] is not None)
        print("Image count:", len(result["images"]))

        if result["middle"]:
            print("Middle keys:", result["middle"].keys())
            print("Page count:", len(result["middle"].get("pages", [])))

        print("=========================================")

        return result


    @staticmethod
    def _safe_extract(zf, out_dir):
        out_dir.mkdir(parents=True, exist_ok=True)
        root = out_dir.resolve()
        for member in zf.infolist():
            dest = (out_dir / member.filename).resolve()
            if dest != root and root not in dest.parents:
                raise ValueError(f"Unsafe ZIP path: {member.filename}")
        zf.extractall(out_dir)


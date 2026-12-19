"""Validate model fields and transfer the raw CSV via a short-lived private URL."""
import base64
import csv
import hashlib
import io
import json
import math
import re
import time
import hmac
import urllib.error
import urllib.parse
import urllib.request
import uuid
import zipfile

MAX_BYTES=5242880
MAX_ROWS=10000
class InputError(ValueError): pass
def safe_tag(value):
    value = str(value or "unknown")
    return value if re.fullmatch(r"[A-Za-z0-9_.:-]{1,128}", value) else "unknown"


class UploadError(RuntimeError):
    def __init__(self, stage, code="unknown", request_id=None):
        super().__init__(f"{stage}未完成；code={safe_tag(code)}；request_id={safe_tag(request_id)}")


class NoRedirect(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        return None


class SignedFileClient:
    def __init__(self, config, bucket_factory=None, opener=None):
        names = ("OSS_BUCKET", "OSS_ENDPOINT", "OSS_ACCESS_KEY_ID", "OSS_ACCESS_KEY_SECRET")
        if any(not config.get(name) for name in names):
            raise InputError("请管理员补齐Secrets中的OSS_BUCKET、OSS_ENDPOINT、OSS_ACCESS_KEY_ID和OSS_ACCESS_KEY_SECRET。")
        bucket = config["OSS_BUCKET"]
        if re.fullmatch(r"[a-z0-9][a-z0-9-]{1,61}[a-z0-9]", bucket) is None:
            raise InputError("OSS_BUCKET名称格式不正确。")
        if config["OSS_ENDPOINT"].rstrip("/") != "https://oss-cn-beijing.aliyuncs.com":
            raise InputError("本修复版使用北京OSS，请填写https://oss-cn-beijing.aliyuncs.com。")
        if bucket_factory is None:
            import oss2
            bucket_factory = lambda: oss2.Bucket(oss2.Auth(config["OSS_ACCESS_KEY_ID"], config["OSS_ACCESS_KEY_SECRET"]), config["OSS_ENDPOINT"], bucket)
        self.bucket_factory = bucket_factory
        self.host = bucket + ".oss-cn-beijing.aliyuncs.com"
        self.opener = opener or urllib.request.build_opener(NoRedirect())

    def upload(self, data, count):
        if not 1 <= len(data) <= MAX_BYTES or type(count) is not int or not 1 <= count <= MAX_ROWS:
            raise InputError("输入大小或记录数不正确。")
        digest = hashlib.sha256(data).hexdigest()
        key = "cmm-input/" + uuid.uuid4().hex + ".csv"
        try:
            bucket = self.bucket_factory()
            bucket.put_object(key, data, headers={"Content-Type": "text/csv; charset=utf-8"})
            url = bucket.sign_url("GET", key, 900, slash_safe=True)
        except Exception as exc:
            raise UploadError("上传私有文件", getattr(exc, "code", "UploadFailed"), getattr(exc, "request_id", None)) from None
        parsed = urllib.parse.urlsplit(url)
        if parsed.scheme != "https" or parsed.hostname != self.host or parsed.port not in (None, 443) or parsed.username or parsed.password:
            raise UploadError("检查下载链接", "UnexpectedDestination")
        try:
            request = urllib.request.Request(url, method="GET", headers={"Accept-Encoding": "identity"})
            with self.opener.open(request, timeout=45) as response:
                if response.status != 200:
                    raise UploadError("核对下载文件", "UnexpectedStatus")
                downloaded = response.read(MAX_BYTES + 1)
        except UploadError:
            raise
        except Exception:
            raise UploadError("核对下载链接", "DownloadFailed") from None
        if len(downloaded) != len(data) or not hmac.compare_digest(hashlib.sha256(downloaded).hexdigest(), digest):
            raise UploadError("核对文件完整性", "HashOrSizeMismatch")
        return {"url": url, "sha256": digest, "bytes": len(data), "records": count}



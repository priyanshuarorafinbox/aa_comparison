"""Tiny S3 layer: download s3:// inputs into a local cache dir, upload the report.

Credentials come from boto3's default chain (env vars, ~/.aws profile, SSO, instance role).
Nothing here stores or hard-codes keys.
"""
import os

INPUT_EXTS = (".json", ".xlsx", ".csv")


def is_s3(path):
    return str(path).startswith("s3://")


def split(uri):
    """'s3://bucket/a/b' -> ('bucket', 'a/b')."""
    bucket, _, key = uri[len("s3://"):].partition("/")
    if not bucket:
        raise ValueError("bad S3 URI: %s" % uri)
    return bucket, key


def client(profile=None, region=None):
    import boto3  # imported lazily so local-only runs don't need AWS set up

    return boto3.Session(profile_name=profile, region_name=region).client("s3")


def _download(s3, bucket, key, dest, size=None):
    if size is not None and os.path.isfile(dest) and os.path.getsize(dest) == size:
        return dest  # already cached
    os.makedirs(os.path.dirname(dest), exist_ok=True)
    tmp = dest + ".part"
    s3.download_file(bucket, key, tmp)
    os.replace(tmp, dest)
    return dest


def fetch(uri, cache_dir, s3, exts=INPUT_EXTS):
    """Mirror an s3:// object or prefix into cache_dir/<bucket>/<key> and return the local path.

    A prefix is listed recursively; only objects ending in `exts` are downloaded, keeping the
    folder structure (the loaders use it to tie each Excel to the JSON in the same session folder).
    Files already in the cache with the same size are not downloaded again.
    """
    bucket, key = split(uri)
    root = os.path.join(cache_dir, bucket)
    if key and not key.endswith("/") and key.lower().endswith(exts):
        return _download(s3, bucket, key, os.path.join(root, key))
    prefix = key if not key or key.endswith("/") else key + "/"
    n = 0
    for page in s3.get_paginator("list_objects_v2").paginate(Bucket=bucket, Prefix=prefix):
        for obj in page.get("Contents", []):
            k = obj["Key"]
            if k.endswith("/") or not k.lower().endswith(exts) or os.path.basename(k).startswith("~$"):
                continue
            _download(s3, bucket, k, os.path.join(root, k), obj.get("Size"))
            n += 1
    if not n:
        raise SystemExit("no %s files found under %s" % ("/".join(exts), uri))
    return os.path.join(root, prefix.rstrip("/")) if prefix else root


def upload_dir(local_dir, uri, s3):
    """Upload every file under local_dir to the s3:// prefix, keeping relative paths."""
    bucket, prefix = split(uri)
    prefix = prefix if not prefix or prefix.endswith("/") else prefix + "/"
    n = 0
    for root, _dirs, names in os.walk(local_dir):
        for name in names:
            path = os.path.join(root, name)
            s3.upload_file(path, bucket, prefix + os.path.relpath(path, local_dir).replace(os.sep, "/"))
            n += 1
    return n

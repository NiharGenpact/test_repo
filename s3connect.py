# import boto3, os
# import pandas as pd
# from io import BytesIO
# from configtest import BUCKET_NAME
# from openpyxl import load_workbook

# # def get_s3_session():
# #         return boto3.Session()   # ECS IAM role
    
# def get_s3_session():
#     if os.getenv("AWS_EXECUTION_ENV"):
#         return boto3.Session()   # ECS IAM role
#     else:
#         return boto3.Session(profile_name="saml")   # Local
 
# def read_excel_from_s3(file_path: str, return_bytes=False, **kwargs):
#     """
#     Fetch Excel file from S3.
#     If return_bytes=True, returns raw bytes instead of pd.DataFrame.
#     """
#     s3 = get_s3_session().client("s3")
#     print(f"🔎 Fetching from S3 bucket={BUCKET_NAME}, key={file_path}")
#     obj = s3.get_object(Bucket=BUCKET_NAME, Key=file_path)
#     file_bytes = obj["Body"].read()
 
#     if return_bytes:
#         return file_bytes
#     else:
#         return pd.read_excel(BytesIO(file_bytes), **kwargs)

# def list_files_in_s3(directory: str):
#     """List all files under a given prefix (like a 'directory') in S3."""
#     s3 = get_s3_session().client("s3")
#     paginator = s3.get_paginator("list_objects_v2")
 
#     keys = []
#     for page in paginator.paginate(Bucket=BUCKET_NAME, Prefix=directory):
#         for obj in page.get("Contents", []):
#             keys.append(obj["Key"])
#     return keys

# def save_excel_to_s3(data, file_path: str):
#     """
#     Save a DataFrame OR dict of DataFrames back to the same S3 path.
#     If dict is passed, all sheets are preserved/written.
#     """
#     s3 = get_s3_session().client("s3")
 
#     output = BytesIO()
#     with pd.ExcelWriter(output, engine="openpyxl") as writer:
#         if isinstance(data, dict):
#             for sheet, df in data.items():
#                 df.to_excel(writer, sheet_name=sheet, index=False)
#         else:
#             data.to_excel(writer, sheet_name="Sheet1", index=False)
 
#     output.seek(0)
#     s3.put_object(Bucket=BUCKET_NAME, Key=file_path, Body=output.getvalue())
#     print(f"✅ Excel successfully updated in S3: s3://{BUCKET_NAME}/{file_path}")
    
    
# def s3_file_exists(file_path: str) -> bool:
#     """
#     Check if a file exists in S3 (by exact key).
#     """
#     s3 = get_s3_session().client("s3")
#     try:
#         s3.head_object(Bucket=BUCKET_NAME, Key=file_path)
#         return True
#     except ClientError as e:
#         if e.response["Error"]["Code"] in ("404", "NoSuchKey"):
#             return False
#         raise



import boto3, os
import pandas as pd
from io import BytesIO
from configtest import BUCKET_NAME
from openpyxl import load_workbook

import glob
# Set this to LOCAL if you don't have S3 access
STORAGE_MODE = os.getenv("STORAGE_MODE", "LOCAL").upper()
LOCAL_DATA_ROOT = os.getenv("LOCAL_DATA_ROOT", os.getcwd())


# def get_s3_session():
#         return boto3.Session()   # ECS IAM role
    
# def get_s3_session():
#     if os.getenv("AWS_EXECUTION_ENV"):
#         return boto3.Session()   # ECS IAM role
#     else:
#         return boto3.Session(profile_name="saml")   # Local


def get_s3_session():
    """
    Returns a boto3 session.
    Automatically disables S3 in LOCAL mode (no AWS profile needed).
    """
    storage_mode = os.getenv("STORAGE_MODE", "LOCAL").upper()
    print(f"======{storage_mode}")

    # 1️⃣ LOCAL MODE → return a dummy session (never used)
    if storage_mode == "LOCAL":
        return boto3.Session()   # harmless; will never be used for S3

    # 2️⃣ RUNNING IN AWS (ECS/Fargate/Lambda etc.)
    if os.getenv("AWS_EXECUTION_ENV"):
        return boto3.Session()   # credentials injected by AWS environment

    # 3️⃣ DEFAULT LOCAL PROFILE MODE
    # Only used if STORAGE_MODE=S3
    try:
        return boto3.Session(profile_name="390070096525_med-av-daas-prod/aif-ces-smba-developer")
    except Exception:
        # Fallback to default AWS chain (env vars, credential files, etc.)
        return boto3.Session()

def _resolve_local_path(path_or_key: str) -> str:
    """
    Map a key-like path (e.g., 'SMBA/Contract/file.xlsx') to a local mirror under LOCAL_DATA_ROOT.
    If an absolute path is provided, use it as-is.
    """
    if os.path.isabs(path_or_key):
        return path_or_key
    return os.path.join(LOCAL_DATA_ROOT, path_or_key)

def read_excel_from_s3(file_path: str, return_bytes=False, **kwargs):
    """
    Unified Excel reader:
    - LOCAL mode: reads from local filesystem (mirror of S3 prefix).
    - S3 mode:    downloads via S3, reads from in-memory bytes.

    If return_bytes=True → returns raw bytes of the Excel file.
    Else → returns a DataFrame (or dict if sheet_name=None).
    """
    # sensible default for xlsx
    kwargs.setdefault("engine", "openpyxl")

    if STORAGE_MODE == "LOCAL":
        local_path = _resolve_local_path(file_path)
        if not os.path.exists(local_path):
            raise FileNotFoundError(f"Local Excel not found: {local_path}")

        if return_bytes:
            with open(local_path, "rb") as f:
                return f.read()
        # Read directly from file path
        return pd.read_excel(local_path, **kwargs)

    s3 = get_s3_session().client("s3")
    print(f"🔎 Fetching from S3 bucket={BUCKET_NAME}, key={file_path}")
    obj = s3.get_object(Bucket=BUCKET_NAME, Key=file_path)
    file_bytes = obj["Body"].read()
 
    if return_bytes:
        return file_bytes
    else:
        return pd.read_excel(BytesIO(file_bytes), **kwargs)
 
# def read_excel_from_s3(file_path: str, return_bytes=False, **kwargs):
#     """
#     Fetch Excel file from S3.
#     If return_bytes=True, returns raw bytes instead of pd.DataFrame.
#     """
#     s3 = get_s3_session().client("s3")
#     print(f"🔎 Fetching from S3 bucket={BUCKET_NAME}, key={file_path}")
#     obj = s3.get_object(Bucket=BUCKET_NAME, Key=file_path)
#     file_bytes = obj["Body"].read()
 
#     if return_bytes:
#         return file_bytes
#     else:
#         return pd.read_excel(BytesIO(file_bytes), **kwargs)

def list_files_in_s3(directory: str):
    # Convert S3 prefix to a local folder
    local_dir = directory.replace("s3://", "")
    local_dir = os.path.join(os.getcwd(), local_dir)

    # Recursively list files
    files = []
    if os.path.exists(local_dir):
        for f in glob.glob(local_dir + "/**/*", recursive=True):
            if os.path.isfile(f):
                files.append(os.path.relpath(f, os.getcwd()).replace("\\", "/"))
    return files
    """List all files under a given prefix (like a 'directory') in S3."""
    s3 = get_s3_session().client("s3")
    paginator = s3.get_paginator("list_objects_v2")
 
    keys = []
    for page in paginator.paginate(Bucket=BUCKET_NAME, Prefix=directory):
        for obj in page.get("Contents", []):
            keys.append(obj["Key"])
    return keys

# def save_excel_to_s3(data, file_path: str):
#     """
#     Save a DataFrame OR dict of DataFrames back to the same S3 path.
#     If dict is passed, all sheets are preserved/written.
#     """
#     s3 = get_s3_session().client("s3")
 
#     output = BytesIO()
#     with pd.ExcelWriter(output, engine="openpyxl") as writer:
#         if isinstance(data, dict):
#             for sheet, df in data.items():
#                 df.to_excel(writer, sheet_name=sheet, index=False)
#         else:
#             data.to_excel(writer, sheet_name="Sheet1", index=False)
 
#     output.seek(0)
#     s3.put_object(Bucket=BUCKET_NAME, Key=file_path, Body=output.getvalue())
#     print(f"✅ Excel successfully updated in S3: s3://{BUCKET_NAME}/{file_path}")




def _resolve_local_output_path(key_like_path: str) -> str:
    """
    Map a key-like path (e.g., 'SMBA/Contract/file.xlsx' or 'bucket/key')
    to a local file path under LOCAL_DATA_ROOT. If an absolute path is given, return as-is.
    """
    if os.path.isabs(key_like_path):
        return key_like_path
    # Normalize to use OS separators under LOCAL_DATA_ROOT
    return os.path.join(LOCAL_DATA_ROOT, key_like_path.replace("/", os.sep))


def save_excel_to_s3(data, file_path: str):
    """
    Save a DataFrame OR dict of DataFrames back to the same path.
    - LOCAL mode: writes to LOCAL_DATA_ROOT/<file_path>
    - S3 mode: uploads to s3://<BUCKET_NAME>/<file_path>
    
    If `data` is a dict: {sheet_name: DataFrame} → multiple sheets.
    If `data` is a DataFrame → written to 'Sheet1'.
    """
    # First, write to an in-memory buffer (common path for both modes)
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        if isinstance(data, dict):
            for sheet, df in data.items():
                # Defensive: ensure it's a DataFrame
                if not isinstance(df, pd.DataFrame):
                    raise TypeError(f"Sheet '{sheet}' is not a DataFrame (got {type(df)}).")
                df.to_excel(writer, sheet_name=str(sheet)[:31], index=False)  # Excel sheet name <= 31 chars
        else:
            if not isinstance(data, pd.DataFrame):
                raise TypeError(f"'data' must be a DataFrame or dict of DataFrames (got {type(data)}).")
            data.to_excel(writer, sheet_name="Sheet1", index=False)

    output.seek(0)

    if STORAGE_MODE == "LOCAL":
        # Write to local mirror path
        local_out = _resolve_local_output_path(file_path)
        os.makedirs(os.path.dirname(local_out), exist_ok=True)
        with open(local_out, "wb") as f:
            f.write(output.getvalue())
        print(f"✅ Excel successfully saved locally: {local_out}")
        return local_out

    # --------- S3 MODE ----------
    bucket = os.getenv("BUCKET_NAME")
    if bucket:
        key = file_path
    else:
        # allow 'bucket/key' form when BUCKET_NAME is not set
        parts = file_path.split("/", 1)
        if len(parts) != 2:
            raise ValueError(
                "In S3 mode, set BUCKET_NAME or pass file_path as 'bucket/key'."
            )
        bucket, key = parts[0], parts[1]

    s3 = get_s3_session().client("s3")
    s3.put_object(Bucket=bucket, Key=key, Body=output.getvalue())
    print(f"✅ Excel successfully updated in S3: s3://{bucket}/{key}")
    return f"s3://{bucket}/{key}"
    
    
def s3_file_exists(file_path: str) -> bool:
    """
    Check if a file exists in S3 (by exact key).
    """
    if STORAGE_MODE == "LOCAL":
        local_path = _resolve_local_path(file_path)
        if not os.path.exists(local_path):
            raise FileNotFoundError(f"Local Excel not found: {local_path}")
        else:
            return True
    s3 = get_s3_session().client("s3")
    try:
        s3.head_object(Bucket=BUCKET_NAME, Key=file_path)
        return True
    except ValueError as e:
        if e.response["Error"]["Code"] in ("404", "NoSuchKey"):
            return False
        raise


def upload_file_to_s3(file_path: str) -> bool:
    """
    Check if a file exists in S3 (by exact key).
    """
    if STORAGE_MODE == "LOCAL":
        local_path = _resolve_local_path(file_path)
        if not os.path.exists(local_path):
            raise FileNotFoundError(f"Local Excel not found: {local_path}")
        else:
            return True
    s3 = get_s3_session().client("s3")
    try:
        s3.head_object(Bucket=BUCKET_NAME, Key=file_path)
        return True
    except ValueError as e:
        if e.response["Error"]["Code"] in ("404", "NoSuchKey"):
            return False
        raise
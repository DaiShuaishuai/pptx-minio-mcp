import os
import tempfile
import unittest
from datetime import datetime, timezone
from unittest.mock import patch

from utils.minio_utils import build_object_key, ensure_pptx_filename, load_minio_config, parse_endpoint


class MinioUtilsTest(unittest.TestCase):
    def test_parse_endpoint_accepts_url_and_port(self):
        endpoint = parse_endpoint("https://www.yunbangong100.com", "31118", "false")

        self.assertEqual(endpoint.endpoint, "www.yunbangong100.com:31118")
        self.assertTrue(endpoint.secure)

    def test_build_object_key_is_user_and_run_isolated(self):
        key = build_object_key(
            user_id="user/123",
            filename="人工智能应用概览.pptx",
            object_prefix="presentations",
            run_id="run-abc",
            now=datetime(2026, 6, 18, tzinfo=timezone.utc),
        )

        self.assertEqual(
            key,
            "presentations/users/user_123/2026/06/18/run-abc/人工智能应用概览.pptx",
        )

    def test_ensure_pptx_filename_adds_extension(self):
        self.assertEqual(ensure_pptx_filename("demo", "ignored"), "demo.pptx")

    def test_load_config_supports_bucket_alias_and_defaults(self):
        env = {
            "MINIO_ENDPOINT": "localhost",
            "MINIO_PORT": "9000",
            "MINIO_USE_SSL": "false",
            "MINIO_ACCESS_KEY": "access",
            "MINIO_SECRET_KEY": "secret",
            "MINIO_BUCKET": "bucket-a",
        }

        with patch.dict(os.environ, env, clear=True):
            config = load_minio_config()

        self.assertEqual(config.upload_endpoint, "localhost:9000")
        self.assertFalse(config.upload_secure)
        self.assertEqual(config.bucket_name, "bucket-a")
        self.assertEqual(config.object_prefix, "presentations")
        self.assertTrue(config.cleanup_local)

    def test_load_config_reads_env_file_and_allows_environment_override(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            env_path = os.path.join(temp_dir, "pptx-minio.env")
            with open(env_path, "w", encoding="utf-8") as env_file:
                env_file.write("\n".join([
                    "MINIO_ENDPOINT=${MINIO_HOST:localhost}",
                    "MINIO_PORT=9000",
                    "MINIO_USE_SSL=false",
                    "MINIO_ACCESS_KEY=file-access",
                    "MINIO_SECRET_KEY=file-secret",
                    "MINIO_BUCKET_NAME=file-bucket",
                ]))

            env = {
                "PPTX_MINIO_ENV_FILE": env_path,
                "MINIO_HOST": "file-host",
                "MINIO_ACCESS_KEY": "env-access",
            }

            with patch.dict(os.environ, env, clear=True):
                config = load_minio_config()

        self.assertEqual(config.upload_endpoint, "file-host:9000")
        self.assertEqual(config.access_key, "env-access")
        self.assertEqual(config.secret_key, "file-secret")
        self.assertEqual(config.bucket_name, "file-bucket")


if __name__ == "__main__":
    unittest.main()

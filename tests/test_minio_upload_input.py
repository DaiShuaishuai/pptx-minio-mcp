import unittest

from tools.minio_upload_tools import _decode_wrapped_input


class WrappedInputParsingTest(unittest.TestCase):
    def test_parses_json_inside_markdown_code_fence_with_trailing_comma(self):
        payload = """
        下面是工具参数：
        ```json
        {
          "title": "人工智能发展历程",
          "topic": "AI 的发展阶段",
          "visual_style": "auto",
        }
        ```
        """

        result = _decode_wrapped_input(payload)

        self.assertEqual(result["title"], "人工智能发展历程")
        self.assertEqual(result["topic"], "AI 的发展阶段")
        self.assertEqual(result["visual_style"], "auto")

    def test_parses_json_string_with_raw_newline_inside_value(self):
        payload = '{"title": "人工智能发展历程", "topic": "1950s：起步\n2000s：数据+算力+算法突破"}'

        result = _decode_wrapped_input(payload)

        self.assertEqual(result["title"], "人工智能发展历程")
        self.assertIn("2000s", result["topic"])

    def test_falls_back_to_title_when_long_input_is_truncated_or_malformed(self):
        payload = '{"title": "人工智能发展历程", "topic": "AI 时间线", "slides": ['

        result = _decode_wrapped_input(payload)

        self.assertEqual(result["title"], "人工智能发展历程")
        self.assertEqual(result["topic"], "AI 时间线")


if __name__ == "__main__":
    unittest.main()

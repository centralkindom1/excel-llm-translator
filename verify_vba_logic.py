import json

def vba_json_escape(s):
    # Simulate VBA iterating over UTF-16 code units (UCS-2 behavior for surrogate pairs)
    utf16_units = s.encode('utf-16-le')
    res = ""
    for i in range(0, len(utf16_units), 2):
        c = int.from_bytes(utf16_units[i:i+2], 'little')

        if c == 34: res += '\\"'
        elif c == 92: res += '\\\\'
        elif c == 47: res += '\\/'
        elif c == 8: res += '\\b'
        elif c == 12: res += '\\f'
        elif c == 10: res += '\\n'
        elif c == 13: res += '\\r'
        elif c == 9: res += '\\t'
        elif c < 32 or c > 127:
            hex_val = hex(c)[2:].upper().zfill(4)
            res += "\\u" + hex_val
        else:
            res += chr(c)
    return '"' + res + '"'

def test_escape():
    print("Testing JsonEscape simulation...")
    tests = [
        ("Hello", '"Hello"'),
        ('He said "Hi"', '"He said \\"Hi\\""'),
        ("Backslash \\", '"Backslash \\\\"'),
        ("NewLine\n", '"NewLine\\n"'),
        ("Tab\t", '"Tab\\t"'),
        ("Chinese 中文", '"Chinese \\u4E2D\\u6587"'),
        ("Emoji 😊", '"Emoji \\uD83D\\uDE0A"')
    ]

    for inp, expected in tests:
        actual = vba_json_escape(inp)
        print(f"Input: {inp!r} -> Actual: {actual}")
        assert actual == expected
        # Verify it's valid JSON and decodes back to original
        parsed = json.loads(actual)
        assert parsed == inp
    print("JsonEscape simulation: ALL PASSED\n")

class VBAJsonParser:
    def __init__(self, buffer):
        self.buffer = buffer
        self.index = 0
        self.length = len(buffer)

    def skip_whitespace(self):
        while self.index < self.length and self.buffer[self.index] in " \t\r\n":
            self.index += 1

    def parse_value(self):
        self.skip_whitespace()
        char = self.buffer[self.index]
        if char == '{': return self.parse_object()
        if char == '[': return self.parse_array()
        if char == '"': return self.parse_string()
        if self.buffer[self.index:self.index+4] == "true":
            self.index += 4
            return True
        if self.buffer[self.index:self.index+5] == "false":
            self.index += 5
            return False
        if self.buffer[self.index:self.index+4] == "null":
            self.index += 4
            return None
        return self.parse_number()

    def parse_object(self):
        obj = {}
        self.index += 1 # {
        self.skip_whitespace()
        if self.buffer[self.index] == '}':
            self.index += 1
            return obj

        while True:
            self.skip_whitespace()
            key = self.parse_string()
            self.skip_whitespace()
            if self.buffer[self.index] != ':':
                raise ValueError(f"Expected : at {self.index}")
            self.index += 1
            self.skip_whitespace()
            val = self.parse_value()
            obj[key] = val
            self.skip_whitespace()
            if self.buffer[self.index] == '}':
                self.index += 1
                break
            if self.buffer[self.index] != ',':
                raise ValueError(f"Expected , at {self.index}")
            self.index += 1
        return obj

    def parse_array(self):
        arr = []
        self.index += 1 # [
        self.skip_whitespace()
        if self.buffer[self.index] == ']':
            self.index += 1
            return arr

        while True:
            self.skip_whitespace()
            val = self.parse_value()
            arr.append(val)
            self.skip_whitespace()
            if self.buffer[self.index] == ']':
                self.index += 1
                break
            if self.buffer[self.index] != ',':
                raise ValueError(f"Expected , at {self.index}")
            self.index += 1
        return arr

    def parse_string(self):
        res = ""
        self.index += 1 # "
        while self.index < self.length:
            char = self.buffer[self.index]
            if char == '"':
                self.index += 1
                return res
            elif char == '\\':
                self.index += 1
                esc = self.buffer[self.index]
                if esc == '"': res += '"'
                elif esc == '\\': res += '\\'
                elif esc == '/': res += '/'
                elif esc == 'b': res += '\b'
                elif esc == 'f': res += '\f'
                elif esc == 'n': res += '\n'
                elif esc == 'r': res += '\r'
                elif esc == 't': res += '\t'
                elif esc == 'u':
                    hex_str = self.buffer[self.index+1:self.index+5]
                    res += chr(int(hex_str, 16))
                    self.index += 4
            else:
                res += char
            self.index += 1
        raise ValueError("Unterminated string")

    def parse_number(self):
        start = self.index
        while self.index < self.length and self.buffer[self.index] in "0123456789.+-eE":
            self.index += 1
        num_str = self.buffer[start:self.index]
        try:
            if "." in num_str or "e" in num_str.lower():
                return float(num_str)
            return int(num_str)
        except:
            return float(num_str)

def test_parser():
    print("Testing JSON parser simulation...")
    # Using \uD83D\uDE0A which is 😊 in UTF-16
    json_str = '{"model": "qwen-plus", "choices": [{"message": {"content": "Hello \\u4E2D\\u6587 \\uD83D\\uDE0A"}}], "usage": {"total_tokens": 10}}'

    parser = VBAJsonParser(json_str)
    result = parser.parse_value()

    print(f"Parsed content: {result['choices'][0]['message']['content']!r}")
    assert result["model"] == "qwen-plus"
    # In Python, chr(0xD83D) + chr(0xDE0A) is NOT 😊, it's two surrogate characters.
    # We need to simulate how Python's json.loads handles it or adjust the test.
    # The VBA parser will return a string with surrogates which Excel UI usually handles.

    expected_content = "Hello 中文 \ud83d\ude0a"
    assert result["choices"][0]["message"]["content"] == expected_content
    assert result["usage"]["total_tokens"] == 10
    print("JSON parser simulation: ALL PASSED\n")

if __name__ == "__main__":
    test_escape()
    test_parser()

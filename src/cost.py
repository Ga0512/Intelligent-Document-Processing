"""Cost tracking for pipeline stages."""

PRICING = {
    "ocr": 0.004,                    # $ per page ($4/1k, both Datalab & Mistral)
    "gemini_flash_input": 0.30e-6,   # $ per input token (OpenRouter)
    "gemini_flash_output": 2.50e-6,  # $ per output token (OpenRouter)
}


class _CostTracker:
    def __init__(self):
        self.reset()

    def reset(self):
        self.ocr_cost = 0.0
        self.ocr_pages = 0
        self.classify_tokens_in = 0
        self.classify_tokens_out = 0
        self.classify_pages = 0
        self.extract_tokens_in = 0
        self.extract_tokens_out = 0
        self.extract_pages = 0

    def add_ocr(self, pages: int):
        self.ocr_pages += pages
        self.ocr_cost += pages * PRICING["ocr"]

    def add_classify(self, prompt_tokens: int, completion_tokens: int):
        self.classify_tokens_in += prompt_tokens
        self.classify_tokens_out += completion_tokens
        self.classify_pages += 1

    def add_extract(self, prompt_tokens: int, completion_tokens: int):
        self.extract_tokens_in += prompt_tokens
        self.extract_tokens_out += completion_tokens
        self.extract_pages += 1

    @property
    def classify_cost(self):
        return (self.classify_tokens_in * PRICING["gemini_flash_input"] +
                self.classify_tokens_out * PRICING["gemini_flash_output"])

    @property
    def extract_cost(self):
        return (self.extract_tokens_in * PRICING["gemini_flash_input"] +
                self.extract_tokens_out * PRICING["gemini_flash_output"])

    @property
    def total(self):
        return self.ocr_cost + self.classify_cost + self.extract_cost

    def to_xlsx(self, path: str, elapsed: float | None = None):
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Cost Summary"

        ws.append(["Stage", "Metric", "Value"])
        ws.append(["OCR", "Pages", self.ocr_pages])
        ws.append(["OCR", "Cost", self.ocr_cost])
        ws.append(["Classification", "Pages", self.classify_pages])
        ws.append(["Classification", "Input tokens", self.classify_tokens_in])
        ws.append(["Classification", "Output tokens", self.classify_tokens_out])
        ws.append(["Classification", "Cost", self.classify_cost])
        ws.append(["Custom Extraction", "Pages", self.extract_pages])
        ws.append(["Custom Extraction", "Input tokens", self.extract_tokens_in])
        ws.append(["Custom Extraction", "Output tokens", self.extract_tokens_out])
        ws.append(["Custom Extraction", "Cost", self.extract_cost])
        if elapsed is not None:
            ws.append(["Tempo", "segundos", round(elapsed)])
            ws.append(["Tempo", "minutos", round(elapsed / 60, 1)])
        ws.append(["Total", "", self.total])
        pages = self.ocr_pages or 1
        ws.append(["Media por pagina", "", self.total / pages])

        for col in ws.columns:
            max_l = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = max_l + 3

        wb.save(path)

    def summary(self) -> str:
        lines = []
        lines.append("── Cost Summary ─────────────────────────")
        lines.append(f"  OCR ({self.ocr_pages}p): ${self.ocr_cost:.6f}")
        lines.append(f"  Classification ({self.classify_pages}p):")
        lines.append(f"    Input:  {self.classify_tokens_in:>7} tok  ${self.classify_tokens_in * PRICING['gemini_flash_input']:.6f}")
        lines.append(f"    Output: {self.classify_tokens_out:>7} tok  ${self.classify_tokens_out * PRICING['gemini_flash_output']:.6f}")
        lines.append(f"    Total:                     ${self.classify_cost:.6f}")
        if self.extract_pages:
            lines.append(f"  Custom Extracao ({self.extract_pages}p):")
            lines.append(f"    Input:  {self.extract_tokens_in:>7} tok  ${self.extract_tokens_in * PRICING['gemini_flash_input']:.6f}")
            lines.append(f"    Output: {self.extract_tokens_out:>7} tok  ${self.extract_tokens_out * PRICING['gemini_flash_output']:.6f}")
            lines.append(f"    Total:                     ${self.extract_cost:.6f}")
        lines.append("  ────────────────────────────────────")
        total_pages = self.ocr_pages
        lines.append(f"  TOTAL: ${self.total:.6f}  |  Media/pag: ${self.total / total_pages:.6f}" if total_pages else "")
        lines.append("────────────────────────────────────────")
        return "\n".join(lines)


_tracker = _CostTracker()


def track() -> _CostTracker:
    return _tracker

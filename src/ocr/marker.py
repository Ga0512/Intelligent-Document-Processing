def run(file_path: str) -> list[dict]:
    from marker.converters.pdf import PdfConverter
    from marker.models import create_model_dict
    from marker.output import text_from_rendered

    converter = PdfConverter(artifact_dict=create_model_dict())
    rendered = converter(file_path)
    text, metadata, images = text_from_rendered(rendered)
    return [{"index": 0, "markdown": text}]

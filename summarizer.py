from transformers import pipeline

# load once
summarizer_pipeline = pipeline("summarization", model="facebook/bart-large-cnn")


class Summarizer:
    def __init__(self, method='bart'):
        # Only 'bart' is supported for now
        self.pipeline = summarizer_pipeline

    def summarize(self, text: str, max_length: int = 120) -> str:
        """
        Summarize text using the pipeline. Returns a single string summary.
        """
        chunk_size = 400
        words = text.split()
        chunks = [" ".join(words[i:i+chunk_size]) for i in range(0, len(words), chunk_size)]
        summaries = []
        for chunk in chunks:
            try:
                out = self.pipeline(chunk, max_length=max_length, min_length=30, do_sample=False)
                summaries.append(out[0]['summary_text'])
            except Exception as e:
                summaries.append(f"[Summarization error: {e}]")
        return ". ".join(summaries)

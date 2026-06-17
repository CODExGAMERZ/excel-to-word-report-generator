import json
import pandas as pd
import numpy as np
import nltk
from collections import Counter

# Try importing textstat and NRCLex
try:
    import textstat
except ImportError:
    textstat = None

try:
    from nrclex import NRCLex
except ImportError:
    NRCLex = None

def download_nltk_resources():
    """Ensure all required NLTK resources are available locally."""
    for resource in ['punkt', 'punkt_tab', 'vader_lexicon']:
        try:
            # Simple check if resource is present
            if resource == 'vader_lexicon':
                nltk.data.find('sentiment/vader_lexicon.zip')
            elif resource == 'punkt_tab':
                nltk.data.find('tokenizers/punkt_tab')
            else:
                nltk.data.find('tokenizers/punkt')
        except LookupError:
            try:
                print(f"Downloading NLTK resource: {resource}...")
                nltk.download(resource, quiet=True)
            except Exception as e:
                print(f"Warning: Failed to download '{resource}': {e}")

# Call downloads on module load to prevent errors later
download_nltk_resources()

def get_sentiment_analyzer():
    from nltk.sentiment import SentimentIntensityAnalyzer
    try:
        return SentimentIntensityAnalyzer()
    except Exception:
        return None

analyzer = get_sentiment_analyzer()

# --- Linguistic Metrics Functions ---

def analyze_text(text):
    """Computes all linguistic metrics for a single string text."""
    text_str = str(text) if text is not None else ""
    words = text_str.split()
    word_cnt = len(words)
    char_cnt = len(text_str)
    
    # Sentence tokenization
    try:
        sentences = nltk.sent_tokenize(text_str)
        sent_cnt = len(sentences)
    except Exception:
        sent_cnt = len([s for s in text_str.split('.') if s.strip()])

    # Paragraph tokenization
    paragraphs = [p for p in text_str.split('\n\n') if p.strip()]
    para_cnt = len(paragraphs)

    # Averages
    avg_word_len = sum(len(w) for w in words) / word_cnt if word_cnt > 0 else 0.0
    avg_sent_len = word_cnt / sent_cnt if sent_cnt > 0 else 0.0

    # Lexical Diversity and Hapax
    words_lower = [w.lower() for w in words]
    lex_div = len(set(words_lower)) / word_cnt if word_cnt > 0 else 0.0
    
    counts = Counter(words_lower)
    hapax_cnt = sum(1 for freq in counts.values() if freq == 1)
    hapax_rat = hapax_cnt / word_cnt if word_cnt > 0 else 0.0

    # Readability
    flesch_ease = 0.0
    flesch_grade = 0.0
    gunning_fog = 0.0
    smog = 0.0
    if textstat and word_cnt > 5:
        try:
            flesch_ease = textstat.flesch_reading_ease(text_str)
            flesch_grade = textstat.flesch_kincaid_grade(text_str)
            gunning_fog = textstat.gunning_fog(text_str)
            smog = textstat.smog_index(text_str)
        except Exception:
            pass

    # Sentiment
    sent_pos = 0.0
    sent_neg = 0.0
    sent_neu = 1.0
    sent_compound = 0.0
    if analyzer:
        try:
            scores = analyzer.polarity_scores(text_str)
            sent_pos = scores.get("pos", 0.0)
            sent_neg = scores.get("neg", 0.0)
            sent_neu = scores.get("neu", 1.0)
            sent_compound = scores.get("compound", 0.0)
        except Exception:
            pass

    # Emotions
    emotions = {
        "Anger": 0.0, "Fear": 0.0, "Anticipation": 0.0, "Trust": 0.0,
        "Surprise": 0.0, "Sadness": 0.0, "Joy": 0.0, "Disgust": 0.0,
        "Positive": 0.0, "Negative": 0.0
    }
    if NRCLex:
        try:
            nrc = NRCLex(text_str)
            freqs = nrc.affect_frequencies
            for emotion in emotions:
                # nrclex emotional keys are lowercase
                emotions[emotion] = freqs.get(emotion.lower(), 0.0)
        except Exception:
            pass

    # Assemble metrics dict
    metrics = {
        "Word Count": word_cnt,
        "Character Count": char_cnt,
        "Sentence Count": sent_cnt,
        "Paragraph Count": para_cnt,
        "Average Word Length": avg_word_len,
        "Average Sentence Length": avg_sent_len,
        "Lexical Diversity": lex_div,
        "Hapax Legomena": hapax_cnt,
        "Hapax Ratio": hapax_rat,
        "Flesch Reading Ease": flesch_ease,
        "Flesch-Kincaid Grade": flesch_grade,
        "Gunning Fog": gunning_fog,
        "SMOG Index": smog,
        "Sentiment Positive": sent_pos,
        "Sentiment Negative": sent_neg,
        "Sentiment Neutral": sent_neu,
        "Sentiment Compound": sent_compound,
    }
    # Add emotions
    for emot, score in emotions.items():
        metrics[f"NRCLex {emot}"] = score

    return metrics

def run_linguistic_analysis(input_json_path, output_xlsx_path):
    """Reads JSON input of texts, runs NLP profiling, and saves the Excel file."""
    with open(input_json_path, 'r', encoding='utf-8') as f:
        data = json.load(f)

    # Validate JSON structure
    if not isinstance(data, dict):
        raise ValueError("JSON input must be a dictionary mapping category names to lists of texts.")

    all_detailed_records = []
    category_summaries = {}

    for category, text_list in data.items():
        if not isinstance(text_list, list):
            # Try to convert single string to list
            if isinstance(text_list, str):
                text_list = [text_list]
            else:
                continue
        
        category_metrics = []
        for text in text_list:
            if not text or not str(text).strip():
                continue
            metrics = analyze_text(text)
            
            # Record detailed results
            detailed_record = {
                "Category": category,
                "Text Snippet": str(text)[:60] + "..." if len(str(text)) > 60 else str(text)
            }
            detailed_record.update(metrics)
            all_detailed_records.append(detailed_record)
            category_metrics.append(metrics)
            
        if category_metrics:
            # Create a DataFrame of metrics for this category to compute averages
            cat_df = pd.DataFrame(category_metrics)
            category_summaries[category] = cat_df.mean()

    if not all_detailed_records:
        raise ValueError("No text content found to analyze.")

    # 1. Build Summary Table
    # Row index: Metric names
    # Columns: Category Averages
    summary_df = pd.DataFrame(category_summaries)
    summary_df.index.name = "Linguistic Feature"
    summary_df.reset_index(inplace=True)

    # 2. Build Detailed Table
    detailed_df = pd.DataFrame(all_detailed_records)

    # Save to Multi-sheet Excel
    with pd.ExcelWriter(output_xlsx_path, engine='openpyxl') as writer:
        summary_df.to_excel(writer, sheet_name='Summary Comparison', index=False)
        detailed_df.to_excel(writer, sheet_name='Detailed Scores', index=False)

    print(f"Linguistic analysis written to Excel: {output_xlsx_path}")
    return summary_df, detailed_df

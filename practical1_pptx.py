"""Practical 1: Generate PowerPoint slides using Python (AI PowerPoint Generator)."""

import argparse
from pathlib import Path
import re
from pptx import Presentation

from gemini_helper import generate_text, resolve_api_key

PROJECT_DIR = Path(__file__).resolve().parent


def build_prompt(topic: str) -> str:
    """Build the slide-generation prompt for Gemini."""
    return f"""
Create a presentation about {topic}.

Generate 5 slides.
For each slide provide:
SLIDE:
TITLE:
POINTS:
Give 3 short bullet points per slide.
""".strip()


def build_sample_slides_text(topic: str) -> str:
    """Return realistic sample slide text so the script also works offline without an API key."""
    return f"""
SLIDE: 1
TITLE: Introduction to {topic}
POINTS:
* Overview of why {topic} matters today
* Key terminology and foundational concepts
* Real-world impact across industries

SLIDE: 2
TITLE: Core Components of {topic}
POINTS:
* Main building blocks and architecture
* How data and workflows connect together
* Common tools used by practitioners

SLIDE: 3
TITLE: Practical Applications
POINTS:
* Everyday productivity and automation examples
* Business and education use cases
* Measurable benefits in time and accuracy

SLIDE: 4
TITLE: Challenges and Best Practices
POINTS:
* Common pitfalls beginners should avoid
* Security, privacy, and reliability checks
* Tips for building maintainable solutions

SLIDE: 5
TITLE: Summary and Next Steps
POINTS:
* Quick recap of the main takeaways
* Recommended hands-on mini projects
* Resources to keep learning {topic}
""".strip()


def _clean_bullet(line: str) -> str:
    """Strip bullet markers, numbering, and simple markdown formatting from a line."""
    cleaned = re.sub(r"^\s*(?:[-*•]+|\d+[.)])\s*", "", line).strip()
    return cleaned.replace("**", "").strip()


def parse_slides(raw_text: str) -> list[tuple[str, list[str]]]:
    """Parse SLIDE / TITLE / POINTS blocks from AI or sample text."""
    if "SLIDE:" not in raw_text:
        raise ValueError("Could not find 'SLIDE:' sections in generated content.")

    # Skip any introductory chatter before the first SLIDE: marker.
    blocks = raw_text.split("SLIDE:")[1:]
    parsed_slides: list[tuple[str, list[str]]] = []

    for block in blocks:
        lines = [line.strip() for line in block.splitlines() if line.strip()]
        if not lines:
            continue

        title = ""
        points: list[str] = []
        in_points = False

        for line in lines:
            upper = line.upper()
            if upper.startswith("TITLE:"):
                title = line.split(":", 1)[1].replace("**", "").strip()
                continue
            if upper.startswith("POINTS:"):
                in_points = True
                inline_point = _clean_bullet(line.split(":", 1)[1])
                if inline_point:
                    points.append(inline_point)
                continue

            if in_points or title:
                cleaned = _clean_bullet(line)
                if cleaned:
                    points.append(cleaned)

        if not title:
            title = f"Slide {len(parsed_slides) + 1}"
        parsed_slides.append((title, points))

    if not parsed_slides:
        raise ValueError("No slides could be parsed from the generated content.")

    return parsed_slides


def create_presentation(slides: list[tuple[str, list[str]]], output_path: Path) -> Path:
    """Build a .pptx deck using Title and Content layout (slide_layouts[1])."""
    prs = Presentation()

    for title, points in slides:
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = title

        body = slide.placeholders[1].text_frame
        for index, point in enumerate(points):
            # Reuse the default first paragraph so there is no blank leading bullet.
            paragraph = body.paragraphs[0] if index == 0 else body.add_paragraph()
            paragraph.text = point

    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    return output_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Practical 1: AI PowerPoint Generator")
    parser.add_argument("--topic", help="Presentation topic (skips interactive prompt)")
    parser.add_argument(
        "--output",
        default=str(PROJECT_DIR / "AI_Presentation.pptx"),
        help="Output .pptx file path",
    )
    parser.add_argument(
        "--offline",
        action="store_true",
        help="Run using built-in sample content without calling Gemini API",
    )
    args = parser.parse_args()

    topic = (args.topic or "").strip()
    if not topic:
        topic = input("Enter presentation topic: ").strip() or "Artificial Intelligence"

    api_key = resolve_api_key(offline=args.offline)
    if api_key:
        print(f"Generating slides about '{topic}' with Gemini...")
        raw_text = generate_text(build_prompt(topic), api_key)
    else:
        print(f"Running in offline demo mode for topic '{topic}'...")
        raw_text = build_sample_slides_text(topic)

    slides = parse_slides(raw_text)
    saved_path = create_presentation(slides, Path(args.output))
    print(f"PowerPoint created successfully ({len(slides)} slides): {saved_path}")


if __name__ == "__main__":
    main()

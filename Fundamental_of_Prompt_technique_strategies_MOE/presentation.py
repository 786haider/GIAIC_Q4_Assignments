from pptx import Presentation
from pptx.util import Inches, Pt

# Create a new presentation
prs = Presentation()

# Helper function to add a slide
def add_slide(title, content_lines):
    slide_layout = prs.slide_layouts[1]  # Title and Content layout
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = title
    content = slide.placeholders[1]
    content.text = "\n".join(content_lines)

# Slides content
slides = {
    "Prompt Engineering & Mixture-of-Experts": [
        "From Fundamental Techniques to Advanced Strategies",
        "By: [Haider Hussain]",
        "Course: [GIAIC/Prompt_Enginiering]"
    ],
    "Introduction": [
        "What is Prompt Engineering?",
        "Why prompts matter in AI models",
        "Relation to model performance and reliability"
    ],
    "Fundamental Prompting Techniques": [
        "Instruction Prompting – Give clear instructions",
        "Few-shot Prompting – Provide examples to guide the model",
        "Chain-of-Thought – Ask model to explain reasoning",
        "Role Prompting – Assign a role to the model",
        "Contextual Prompting – Provide relevant background information"
    ],
    "Advanced Prompting Strategies": [
        "Self-Consistency – Generate multiple answers and choose the most consistent",
        "Tree-of-Thought – Explore reasoning branches before final answer",
        "ReAct – Combine reasoning with actions",
        "Prompt Chaining – Link multiple prompts sequentially",
        "Prompt Tuning / Soft Prompts – Learnable prompt embeddings"
    ],
    "Mixture-of-Experts (MoE)": [
        "Divide model into specialized 'experts'",
        "Router selects experts per input for efficiency",
        "Advantages: Efficiency, Scalability, Task specialization"
    ],
    "MoE in Modern LLMs": [
        "Used in models like GPT-4-MoE, Switch Transformers, Gemini 1.5",
        "Large models with reduced compute cost",
        "Example: GPT-5 could route prompts to specific expert modules"
    ],
    "Prompt Testing Framework": [
        "Objective: Evaluate how prompt changes affect model outputs",
        "See next slide for documentation table"
    ],
    "Prompt Version Table": [
        "v1.0 – Generate blog post | GPT-4 | Temp 0.7 | Good | Tone too formal",
        "v1.1 – Added tone guidance | GPT-4 | Temp 0.7 | Better | Friendly tone",
        "v1.2 – Short version | GPT-5 | Temp 0.6 | Excellent | Concise & clear",
        "v1.3 – Creative mode | GPT-5 | Temp 1.0 | Mixed | Creative but less factual",
        "v1.4 – Strict style | GPT-5 | Temp 0.4 | Average | Structured but dull"
    ],
    "Observations": [
        "Lower temperature → More predictable results",
        "Higher temperature → More creative output",
        "Model version affects coherence and depth",
        "Prompt clarity strongly influences quality"
    ],
    "Key Takeaways": [
        "Clear, structured prompts yield better results",
        "Iterative testing improves reliability",
        "Advanced prompting + MoE = Efficient AI performance"
    ],
    "References": [
        "OpenAI (2025) – Prompt Engineering Guide",
        "Google Research (2023) – Switch Transformer",
        "Lilian Weng (2024) – Prompt Engineering & CoT",
        "YouTube: How To Use ChatGPT The Right Way (2025)",
        "YouTube: Context Engineering Clearly Explained"
    ]
}

# Add slides to presentation
for title, content in slides.items():
    add_slide(title, content)

# Save the presentation
pptx_path = "Prompt_Engineering_and_Mixture_of_Experts_Presentation.pptx"
prs.save(pptx_path)

pptx_path

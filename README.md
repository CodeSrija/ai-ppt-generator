# AI PPT Generator

An LLM-powered presentation generation system that creates structured PowerPoint decks from user prompts using LiteLLM.

## Features

- Generate PowerPoint presentations from natural language prompts
- AI-assisted slide structuring and content generation
- Prompt-engineering workflow using LiteLLM
- Modular and lightweight Python architecture
- Automated deck creation pipeline
- Demo walkthrough and execution videos included

## Tech Stack

- Python
- LiteLLM
- Prompt Engineering
- PowerPoint Automation
- LLM APIs

## Project Structure

```text
ai-ppt-generator/
├── demos/
│   ├── code-execution-demo.mp4
│   ├── code-walkthrough.mp4
│   └── flowchart-walkthrough.mp4
├── deckmaker.py
├── requirements.txt
├── README.md
├── .gitignore
└── LICENSE
``````

## Setup

Clone the repository:

```bash
git clone https://github.com/CodeSrija/ai-ppt-generator.git
cd ai-ppt-generator
```

Create and activate Anaconda environment (Windows):

```bash
conda create -n aippt python=3.10
conda activate aippt
```

Install dependencies:

```bash
pip install -r requirements.txt
```

Run the application:

```bash
python deckmaker.py
```

## Demo Videos

- `code-execution-demo.mp4`
- `code-walkthrough.mp4`
- `flowchart-walkthrough.mp4`

## Future Improvements

- Streamlit or React frontend
- Multi-agent workflow orchestration
- Template customization support
- Export to Google Slides
- Cloud deployment support
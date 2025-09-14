# Vibe Excel

Vibe Excel is a CLI-based tool that allows you to interact with Excel files through natural language commands using AI agents.

## Agentic AI vs Agent Workflows

### Agentic AI
Agentic AI refers to AI systems that can autonomously take actions to accomplish goals. In Vibe Excel, the AI agent interprets natural language requests and determines which Excel operations to execute to fulfill those requests.

### Agent Workflows
Agent workflows are structured processes that define how agents interact with tools and environments. Vibe Excel uses LangGraph's ReAct (Reasoning and Acting) workflow, which allows the AI to reason about your request and then select and execute the appropriate Excel manipulation tools.

## Installation

### Option 1: Install from GitHub
```sh
pip install git+https://github.com/username/vibe-excel.git
```

### Option 2: Clone and Install
```sh
git clone https://github.com/username/vibe-excel.git
cd vibe-excel
pip install -e .
```

### LLM Provider Support

Currently, Vibe Excel supports:
- **Ollama** (default) - To enable Ollama support, install with:
  ```sh
  pip install -e ".[ollama]"
  ```

## Usage

### Interactive Chat Mode

Start an interactive session with the Excel agent:

```sh
vibexl chat --provider ollama --model gpt-oss:latest
```

Options:
- `-p, --provider`: LLM provider (default: "ollama")
- `-m, --model`: Model name (default: "gpt-oss:latest")
- `-t, --temperature`: Sampling temperature (default: 0)
- `-x, --max-tokens`: Max tokens for response (default: -1, meaning no limit)
- `-b, --base-url`: Base URL for the LLM provider, if needed

Example interaction:
```
> Create a new workbook called budget.xlsx with a sheet named "Expenses"
```

### Single Command Execution

Execute a single Excel operation:

```sh
vibexl exec --provider ollama --model gpt-oss:latest "Create a workbook called sales.xlsx and add a sheet named 'Q1 Sales'"
```

Options are the same as for the chat command.

## Examples

### Creating and Modifying Excel Files

```sh
# Create a new workbook
vibexl exec "Create a new workbook called budget.xlsx"

# Add data to a worksheet
vibexl exec "In budget.xlsx, create a sheet called 'Income' and add columns for Month, Amount, and Source"

# Apply formatting
vibexl exec "In budget.xlsx, make the header row bold and add light blue background"
```

### Data Analysis

```sh
# Create a chart
vibexl exec "Create a bar chart in budget.xlsx showing monthly expenses"

# Add formulas
vibexl exec "In budget.xlsx, add a Total row at the bottom that sums all expense amounts"
```

## Available Tools

Vibe Excel includes tools for:
- File operations (creating, renaming, deleting workbooks)
- Sheet management
- Cell operations
- Styling and formatting
- Range operations
- Conditional formatting
- Chart creation

Each tool is accessible through natural language commands to the agent.
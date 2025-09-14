import click
from yaspin import yaspin
from yaspin.spinners import Spinners
from .agent import make_agent

DEFAULT_MODEL = "gpt-oss:latest"
DEFAULT_MODEL_PROVIDER = "ollama"
DEFAULT_MAX_TOKENS = -1
DEFAULT_TEMPERATURE = 0
RECURSION_LIMIT = 500

@click.group()
def main():
    """Vibe Excel CLI - chat with your Excel files."""
    pass

@main.command()
@click.option("-p", "--provider", default=DEFAULT_MODEL_PROVIDER, help="LLM provider, e.g. ollama")
@click.option("-m", "--model", default=DEFAULT_MODEL, help="Model name to use")
@click.option("-t", "--temperature", default=DEFAULT_TEMPERATURE, help="Sampling temperature", type=float)
@click.option("-x", "--max-tokens", default=DEFAULT_MAX_TOKENS, help="Max tokens for response")
@click.option("-b", "--base-url", default="", help="Base URL for the LLM provider (if needed)")
def chat(provider, model, temperature, max_tokens, base_url):
    """
    Interactive chat with Excel tooling.
    """
    try:
        agent = make_agent(
            provider=provider,
            model=model,
            temperature=temperature,
            max_tokens=max_tokens,
            base_url=base_url
        )
    except ValueError as e:
        click.echo(f"❌ Error creating agent: {e}")
        return
    except ImportError as e:
        click.echo(f"❌ Error: {e}")
        return

    click.echo(f"📊 Vibe Excel using {provider}:{model} — type 'exit' to quit.")
    while True:
        query = click.prompt("> ")
        if query.lower() in ["exit", "quit"]:
            break
        try:
            with yaspin(Spinners.dots) as spinner:
                response = agent.invoke(
                    {"messages": [{"role": "user", "content": query}]},
                    config={"configurable": {"thread_id": "xoxo"}, "recursion_limit": RECURSION_LIMIT},
                )
            click.echo("\n" + response["messages"][-1].text())
            click.echo("-" * 40)
        except Exception as e:
            click.echo(f"❌ Error: {e}")

@main.command()
@click.option("-p", "--provider", default=DEFAULT_MODEL_PROVIDER, help="LLM provider, e.g. ollama")
@click.option("-m", "--model", default=DEFAULT_MODEL, help="Model name to use")
@click.option("-t", "--temperature", default=DEFAULT_TEMPERATURE, help="Sampling temperature")
@click.option("-x", "--max-tokens", default=DEFAULT_MAX_TOKENS, help="Max tokens for response")
@click.option("-b", "--base-url", default="", help="Base URL for the LLM provider (if needed)")
@click.argument("query")
def exec(provider, model, query, temperature, max_tokens, base_url):
    """
    Run a single command of Excel manipulation.
    """
    try:
        agent = make_agent(
            provider=provider,
            model=model,
            temperature=temperature,
            max_tokens=max_tokens,
            base_url=base_url,
        )
    except ValueError as e:
        click.echo(f"❌ Error creating agent: {e}")
        return
    except ImportError as e:
        click.echo(f"❌ Error: {e}")
        return
    
    click.echo(f"> {query}")
    try:
        with yaspin(Spinners.dots, text="Thinking...", color="cyan") as spinner:
                response = agent.invoke(
                    {"messages": [{"role": "user", "content": query}]},
                    config={"configurable": {"thread_id": "xoxo"}, "recursion_limit": RECURSION_LIMIT},
                )
        click.echo("\n" + response["messages"][-1].text())
        click.echo("-" * 40)
    except Exception as e:
        click.echo(f"❌ Error: {e}")

if __name__ == "__main__":
    main()


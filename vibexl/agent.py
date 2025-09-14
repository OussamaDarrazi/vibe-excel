from langchain.chat_models import init_chat_model
from langgraph.prebuilt import create_react_agent
from langgraph.checkpoint.memory import InMemorySaver
from .tools import excel_tools


def make_agent(
        provider: str,
        model: str,
        temperature: float = 0,
        base_url: str = "",
        max_tokens: int = -1,
        prompt: str = "You are an expert excel agent. You can use the following tools to help you with excel related tasks. Remember that you're a cli based agent, so answer in plain text, do not use fancy formatting through '**', '##', tables or markdown.",
        **kwargs
    ):
    chat_model = init_chat_model(
        model_provider=provider,
        model=model,
        temperature=temperature,
        base_url=base_url if base_url else None,
        max_tokens=max_tokens if max_tokens > 0 else None,
        **kwargs
    )
    agent = create_react_agent(
        model=chat_model,
        tools=[*excel_tools],
        checkpointer=InMemorySaver(),
        prompt=prompt
    )
    
    return agent
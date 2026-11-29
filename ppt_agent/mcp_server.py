"""Read-only Model Context Protocol tools for planning and illustration."""

from mcp.server.fastmcp import FastMCP

from ppt_agent.media import search_images
from ppt_agent.themes import recommend_theme
from ppt_agent.retrieval import rank_passages

server = FastMCP("PPT Agent Tools")


@server.tool()
def recommend_ppt_theme(topic: str, keyword: str = "") -> dict:
    """Recommend a native PPT theme using explicit keywords and the presentation topic."""
    return {"theme": recommend_theme(topic, keyword)}


@server.tool()
def find_ppt_evidence(query: str, materials: list[dict], limit: int = 12) -> dict:
    """Find relevant source lines and retain their material IDs and line numbers."""
    return {"matches": rank_passages(query, materials, limit)}


@server.tool()
def search_slide_images(query: str, limit: int = 6) -> dict:
    """Search Wikimedia Commons for reusable bitmap illustrations with source and license."""
    return {"images": [item.model_dump(mode="json") for item in search_images(query, limit)]}


if __name__ == "__main__":
    server.run(transport="stdio")

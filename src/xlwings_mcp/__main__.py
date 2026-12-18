import asyncio
import sys
import traceback

import typer


def _make_stderr_safe() -> None:
    """Avoid UnicodeEncodeError on consoles with legacy code pages (e.g. cp1252)."""
    try:
        sys.stderr.reconfigure(errors="backslashreplace")
    except (AttributeError, ValueError):
        pass


def _say(message: str = "") -> None:
    """Status output goes to stderr. stdout is reserved for JSON-RPC in stdio mode."""
    print(message, file=sys.stderr, flush=True)


_make_stderr_safe()

app = typer.Typer(
    help="Excel MCP Server",
    invoke_without_command=True  # run stdio mode when no subcommand is given
)

@app.callback()
def callback(ctx: typer.Context):
    """
    Run in stdio mode when no subcommand is given.
    """
    if ctx.invoked_subcommand is None:
        stdio()

def _run(title: str, runner) -> None:
    _say(f"Excel MCP Server - {title}")
    _say("-" * (len(title) + 19))
    _say("Press Ctrl+C to exit")
    try:
        runner()
    except KeyboardInterrupt:
        _say("\nShutting down server...")
    except Exception as e:
        _say(f"\nError: {e}")
        traceback.print_exc(file=sys.stderr)
    finally:
        _say("Service stopped.")

@app.command()
def sse():
    """Start Excel MCP Server in SSE mode"""
    from .server import run_sse
    _run("SSE mode", lambda: asyncio.run(run_sse()))

@app.command()
def streamable_http():
    """Start Excel MCP Server in streamable HTTP mode"""
    from .server import run_streamable_http
    _run("Streamable HTTP mode", lambda: asyncio.run(run_streamable_http()))

@app.command()
def stdio():
    """Start Excel MCP Server in stdio mode"""
    from .server import run_stdio
    _run("Stdio mode", run_stdio)

if __name__ == "__main__":
    app()

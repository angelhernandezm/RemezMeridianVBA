# ============================================================================
# Remez for Excel
# File: ask_through_meridian.py
# Author: Angel Hernandez (me@angelhernandezm.com)
# Description:
# Tests the Ask tab's code against Meridian's COM class.
#
# License: MIT
# ============================================================================
#
# MIT License
#
# Copyright (c) 2026 Angel Hernandez
#
# Permission is hereby granted, free of charge, to any person obtaining a copy
# of this software and associated documentation files (the "Software"), to deal
# in the Software without restriction, including without limitation the rights
# to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
# copies of the Software, and to permit persons to whom the Software is
# furnished to do so, subject to the following conditions:
#
# The above copyright notice and this permission notice shall be included in all
# copies or substantial portions of the Software.
#
# THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
# IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
# FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
# AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
# LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
# OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
# SOFTWARE.
# ============================================================================

"""Run the workbook's Ask code in LibreOffice against Meridian's own COM class, with a stand-in for the AI service.

    python tests/ask_through_meridian.py --meridian ../meridian

Needs the .NET 10 SDK, a checkout of github.com/angelhernandezm/meridian (v1.1.0) and LibreOffice with its Python bridge. No key
is needed. The class is called directly, not through Windows COM: Meridian's own tests cover that part.
"""

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import uno  # noqa: F401  (makes the com.sun.star imports work)
import unohelper
from com.sun.star.lang import IllegalArgumentException
from com.sun.star.script import XInvocation

from compare_with_python import ROOT, without_dialog, open_workbook

LOOKUPS = [("get_passage", {"reference": "Genesis 1:1", "version": "WLC"}), ("search_scripture", {"query": '"living water"', "book": "John"}),
           ("word_pattern", {"words": "covenant", "version": "KJV"}), ("compare_versions", {"reference": "Genesis 6:1"}),
           ("compare_passages", {"first": "Exodus 14:21-31", "second": "Joshua 3:14-17"}), ("look_up_number", {"number": 40}),
           ("gematria", {"text": "חי"}), ("cross_references", {"reference": "Genesis 22:8", "version": None})]


class AI(BaseHTTPRequestHandler):
    """A stand-in for the AI service. It answers by what the newest question says, and keeps every request."""
    requests = []

    def do_POST(self):
        """Answer one request: with lookups to run, with text, or with an error."""
        request = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
        self.requests.append(request)
        question, answered = "", False
        for message in request["messages"]:
            parts = message["content"] if isinstance(message["content"], list) else [{"type": "text", "text": message["content"]}]
            if message["role"] == "user" and parts[0]["type"] == "text":
                question, answered = parts[0]["text"], False
            answered = answered or parts[0]["type"] == "tool_result"
        question = question.split("=== My next question ===\n")[-1]
        # An answer that asks for lookups, each given as a name and its arguments.
        ask = lambda calls: ("tool_use", [{"type": "tool_use", "id": f"toolu_{len(self.requests)}_{i}", "name": n, "input": g}  # noqa: E731
                                          for i, (n, g) in enumerate(calls)])
        # An answer with text.
        say = lambda text, reason="end_turn": (reason, [{"type": "text", "text": text}])  # noqa: E731
        if "wrong key" in question:
            return self.reply(401, {"type": "error", "error": {"type": "authentication_error", "message": "invalid x-api-key"}})
        if "busy" in question:
            return self.reply(429, {"type": "error", "error": {"type": "rate_limit_error", "message": "slow down"}})
        if "slow" in question:
            time.sleep(15)
        if "endless" in question:
            reason, content = ask([("get_passage", {"reference": "John 3:16"})])
        elif "everything" in question and not answered:
            reason, content = ask(LOOKUPS)
        elif "John 3:16" in question and not answered:
            reason, content = ask([("get_passage", {"reference": "John 3:16", "version": "KJV"}), ("get_passage", {"reference": "John 99"})])
        elif "cut off" in question:
            reason, content = say("In the beg", "max_tokens")
        elif "declined" in question:
            reason, content = say("", "refusal")
        else:
            reason, content = say("Aquí está.\n[[KJV|John 3:16]]")
        self.reply(200, {"id": "msg_1", "type": "message", "role": "assistant", "model": request["model"], "content": content,
                         "stop_reason": reason, "stop_sequence": None, "usage": {"input_tokens": 1, "output_tokens": 1}})

    def reply(self, status, body):
        """Send an answer. Nothing happens if the question was stopped in the meantime.

        Args:
            status: The HTTP status.
            body: What to send as JSON.
        """
        data = json.dumps(body).encode()
        try:
            self.send_response(status)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
        except ConnectionError:
            pass                        # the question was stopped

    def log_message(self, *args):
        """Keep the server from printing a line for every request.

        Args:
            *args: What it would have printed.
        """
        pass


class Service(unohelper.Base, XInvocation):
    """What CreateObject("Meridian.AgentService") gives on Windows, for Basic code."""

    def __init__(self, bridge):
        """Wrap a running bridge.

        Args:
            bridge: The process of tests/bridge.
        """
        self.bridge, self.while_waiting = bridge, None

    def invoke(self, name, arguments, _indexes, _changed):
        """Call a method of Meridian's class through the bridge.

        Args:
            name: The method's name.
            arguments: What to pass to it.
            _indexes: Not used. LibreOffice passes it.
            _changed: Not used. LibreOffice passes it.

        Returns:
            What the method returned, and two empty lists for arguments it might have changed.

        Raises:
            IllegalArgumentException: The method failed. The message is Meridian's.
        """
        if name == "WaitForRun" and self.while_waiting:
            self.while_waiting()
        self.bridge.stdin.write(json.dumps([name, *arguments]) + "\n")
        self.bridge.stdin.flush()
        answer = json.loads(self.bridge.stdout.readline())
        if answer["error"]:
            raise IllegalArgumentException(answer["error"], self, 0)
        return answer["result"], (), ()

    def hasMethod(self, name):
        """Tell LibreOffice whether a name is a method.

        Args:
            name: The name.

        Returns:
            Always True. The bridge finds out when it is called.
        """
        return True

    def hasProperty(self, name):
        """Tell LibreOffice whether a name is a property.

        Args:
            name: The name.

        Returns:
            Always False, because the class only has methods.
        """
        return False

    def getIntrospection(self):
        """Tell LibreOffice more about the object, which it doesn't need.

        Returns:
            None.
        """
        return None


def main():
    """Run every check and print its result.

    Returns:
        The exit code: 0 if all of them passed, or else 1.
    """
    options = argparse.ArgumentParser()
    options.add_argument("--meridian", type=Path, required=True)
    given = options.parse_args()
    failures = 0

    def check(what, passed, seen=""):
        """Print whether a check passed, and count it if it didn't.

        Args:
            what: What was checked.
            passed: Whether it is as it should be.
            seen: What to show if it isn't.
        """
        nonlocal failures
        failures += not passed
        print(("ok    " if passed else "FAIL  ") + what + ("" if passed else f"\n      {str(seen)[:1500]}"))

    server = ThreadingHTTPServer(("127.0.0.1", 0), AI)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    with tempfile.TemporaryDirectory() as folder:
        project = shutil.copytree(ROOT / "tests" / "bridge", f"{folder}/project")
        subprocess.run(["dotnet", "build", project, "-v", "q", "--nologo", f"-p:Meridian={given.meridian.resolve()}",
                        "-o", f"{folder}/bridge"], check=True)
        bridge = subprocess.Popen(["dotnet", f"{folder}/bridge/bridge.dll"], stdin=subprocess.PIPE, stdout=subprocess.PIPE, encoding="utf-8",
                                  env=os.environ | {"MERIDIAN_DEFAULT_PROVIDER": "Anthropic", "MERIDIAN_ANTHROPIC_API_KEY": "stand-in",
                                                    "MERIDIAN_ANTHROPIC_BASE_URL": f"http://127.0.0.1:{server.server_port}"})
        service = Service(bridge)
        with open_workbook(2103, without_dialog(folder)) as function:
            def ask(question, conversation=""):
                """Ask a question through the workbook.

                Args:
                    question: The question.
                    conversation: The chat so far, when one is being reopened.

                Returns:
                    The answer, the requests that the AI got, and the seconds it took.
                """
                AI.requests.clear()
                began = time.time()
                answer = function("AskWith").invoke((service, question, conversation), (), ())[0]
                return answer, list(AI.requests), time.time() - began

            def results(request):
                """Find the results of lookups in a request.

                Args:
                    request: A request that the AI got.

                Returns:
                    The text of each result, in order.
                """
                return [part["content"] if isinstance(part["content"], str) else "".join(x["text"] for x in part["content"])
                        for message in request["messages"] if isinstance(message["content"], list)
                        for part in message["content"] if part["type"] == "tool_result"]

            answer, sent, _ = ask("What does John 3:16 say?")
            check("the answer comes back", answer.startswith("Aquí está.\n[[KJV|John 3:16]]\nLOOKUPS"), answer)
            check("lookups are noted for the history", answer.endswith("get_passage: John 3:16, KJV\nget_passage: John 99"), answer)
            check("the AI gets the 8 tools and the instructions", len(sent[0]["tools"]) == 8 and "You are Remez" in json.dumps(sent[0]["system"]), sent[0])
            check("the prompt is cached", "cache_control" in json.dumps(sent[0]), sent[0])
            check("the AI gets the verse", "For God so loved the world" in results(sent[1])[0], sent[1]["messages"])
            check("a mistake is explained to the AI", results(sent[1])[1].startswith("That didn't work"), results(sent[1])[1])

            answer, sent, _ = ask("And what follows?")
            check("a second question keeps the first one's lookups", "For God so loved the world" in results(sent[0])[0], sent)

            answer, sent, _ = ask("Try everything")
            found = results(sent[-1])[2:]
            for (name, _), result, expected in zip(LOOKUPS, found, ("Genesis 1:1: ב", "John 4:10", "299 uses", "WLC", "waters", "Testing", "Total: 18", "John 1:29"),
                                                   strict=True):
                check(f"{name} works", expected in result and "didn't work" not in result, result)

            # Presses Stop as soon as the AI has the question.
            service.while_waiting = lambda: AI.requests and function("PressStop").invoke((), (), ())
            answer, sent, took = ask("A slow question")
            service.while_waiting = None
            check("a question can be stopped midway", answer == "ERROR Stopped." and took < 8, (answer, took))
            answer, sent, _ = ask("Still there?")
            check("the chat goes on after stopping", answer.startswith("Aquí") and "Try everything" in json.dumps(sent[0]), answer)
            check("the stopped question is not sent again", "slow question" not in json.dumps(sent[0]), sent[0]["messages"][-3:])

            answer, _, _ = ask("This gets cut off")
            check("a cut-off answer says so", "reached the length limit" in answer, answer)
            answer, _, _ = ask("This is declined")
            check("a declined question says so", "declined to answer" in answer, answer)
            answer, _, _ = ask("With the wrong key")
            check("a wrong key is explained", "didn't accept the API key" in answer, answer)
            answer, _, _ = ask("When it is busy")
            check("a busy service is explained", "very busy" in answer, answer)
            answer, sent, _ = ask("endless")
            check("endless lookups are ended", "kept looking things up" in answer and len(sent) < 45, (answer, len(sent)))

            function("StartNewChat").invoke((), (), ())
            answer, sent, _ = ask("Go on", "=== PERSON ===\nFirst question\n\n=== REMEZ ===\nFirst answer\n\n")
            check("a reopened chat is retold once", len(sent[0]["messages"]) == 1 and "First answer" in json.dumps(sent[0]["messages"]), sent)
        bridge.stdin.close()
        bridge.wait(20)
    server.shutdown()
    print(f"{failures} failed")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())

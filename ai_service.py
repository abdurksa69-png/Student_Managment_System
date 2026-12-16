"""
ai_service.py
==========================================================================
General-purpose AI assistant backend for the Student Management System.

Supported providers:
    1. Anthropic Claude
    2. OpenAI GPT
    3. Google Gemini

Provider choice:
    - ai_config.json "provider" = "auto" | "anthropic" | "openai" | "gemini"
    - "auto" -> Anthropic -> OpenAI -> Gemini (first one with a key)
    - If the chosen provider FAILS, the other providers that have a key
      are tried automatically before falling back to offline mode.

Model choice:
    - Each provider has a list of candidate models. If one is rejected as
      "not found" the next one is tried automatically, and the working one
      is remembered.
    - A remembered model that starts failing (404 / deprecated) is dropped
      so it does not pin position 0 forever.
    - Override in ai_config.json with "anthropic_model", "openai_model",
      "gemini_model" if you want a specific model.

If no API key is configured, the application uses offline mode.

Requires:
    pip install requests
==========================================================================
"""

import os
import json
import time
from collections import Counter


# ==============================================================
# REQUESTS LIBRARY
# ==============================================================

try:
    import requests
    REQUESTS_AVAILABLE = True
except ImportError:
    REQUESTS_AVAILABLE = False


# ==============================================================
# CONFIGURATION
# ==============================================================

CONFIG_FILE = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "ai_config.json"
)


# ==============================================================
# SYSTEM PROMPT
# ==============================================================

SYSTEM_PROMPT = """
You are a friendly and capable AI assistant inside a desktop
Student Management System.

You are a FULL general-purpose AI assistant.

You can help with:

- General knowledge
- Writing
- Editing
- Explaining concepts
- Mathematics
- Programming
- Code debugging
- Brainstorming
- Study help
- Planning
- Translation
- Advice
- Student management questions
- Any normal AI assistant task

The application may provide the current student roster as JSON.

When the user asks about students, departments, blood groups,
gender, attendance, contact information, or other student data,
use the provided student data.

Do not invent student information.

For questions unrelated to students, simply answer normally.

Keep responses reasonably concise because the response appears
inside a desktop chat interface.
"""

ASK_SYSTEM_PROMPT = (
    "You are a precise data-processing assistant. "
    "Follow the requested output format exactly and add nothing else."
)


# ==============================================================
# HELPERS
# ==============================================================

def _load_config():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as file:
                data = json.load(file)
                return data if isinstance(data, dict) else {}
        except Exception:
            return {}
    return {}


def _save_config(config):
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as file:
            json.dump(config, file, indent=2)
        return True
    except Exception:
        return False


def _clean_key(value):
    """Remove whitespace, wrapping quotes and a stray 'Bearer ' prefix."""
    if not value:
        return ""
    value = str(value).strip().strip('"').strip("'").strip()
    if value.lower().startswith("bearer "):
        value = value[7:].strip()
    return value


class AIError(Exception):
    """Raised for any AI provider failure."""

    def __init__(self, message, status=None, model_problem=False, retryable=False):
        super().__init__(message)
        self.status = status
        self.model_problem = model_problem   # True -> try next candidate model
        self.retryable = retryable           # True -> temporary (overload / rate limit), retry


def _http_error(name, response):
    """Build a readable AIError from a failed HTTP response."""
    message = ""
    try:
        data = response.json()
        err = data.get("error", data) if isinstance(data, dict) else data
        if isinstance(err, dict):
            message = err.get("message") or json.dumps(err)[:300]
        else:
            message = str(err)[:300]
    except Exception:
        message = (response.text or "")[:300]

    low = message.lower()
    model_problem = (
        response.status_code == 404
        or (
            "model" in low
            and any(w in low for w in (
                "not found", "not supported", "does not exist",
                "invalid model", "unknown model", "no longer available",
                "deprecated", "not available"
            ))
        )
    )

    retryable = (
        response.status_code in (429, 500, 502, 503, 504, 529)
        or any(w in low for w in ("overloaded", "high demand", "unavailable", "try again"))
    ) and response.status_code not in (401, 403)

    hint = ""
    if response.status_code in (401, 403) and not model_problem:
        hint = " (API key rejected - check the key in Settings)"
    elif response.status_code == 429:
        hint = " (rate limit / quota exceeded)"

    return AIError(
        f"{name} HTTP {response.status_code}: {message or 'no details'}{hint}",
        status=response.status_code,
        model_problem=model_problem,
        retryable=retryable
    )


# ==============================================================
# AI SERVICE
# ==============================================================

class AIService:

    PROVIDER_ORDER = ["anthropic", "openai", "gemini"]

    ENV_VARS = {
        "anthropic": "ANTHROPIC_API_KEY",
        "openai": "OPENAI_API_KEY",
        "gemini": "GEMINI_API_KEY",
    }

    # ------------------------------------------------------------------
    # Candidate models, tried in order until one is accepted.
    #   * Every ID below was verified against the provider's current
    #     model documentation (Dec 2026).
    #   * Each provider has MULTIPLE candidates so the auto-fallback in
    #     _call_provider() actually has something to fall over to.
    #   * "gemini-3.5-flash" was removed because that model does NOT
    #     exist on Google's API (only "gemini-3.5-flash-lite" does).
    #     Using a non-existent model was the #1 reason Gemini calls
    #     404'd and the app dropped to offline mode.
    # ------------------------------------------------------------------
    DEFAULT_MODELS = {
        "anthropic": [
            "claude-sonnet-5-5",     # current Sonnet (active)
            "claude-sonnet-4-6",     # legacy Sonnet (still active)
            "claude-haiku-5-5",      # fast / cheap fallback
        ],
        "openai": [
            "gpt-4.1-mini",          # current cheap tier
            "gpt-4.1",               # current mid tier
            "gpt-4o-mini",           # legacy (shuts off 14 Jan 2027)
        ],
        "gemini": [
            "gemini-3.8-flash",      # current Flash
            "gemini-3.6-flash",      # current Flash (alt)
            "gemini-3.5-flash-lite", # current cheap Flash (NOT "gemini-3.5-flash")
        ],
    }

    # Kept for backward compatibility with older code
    ANTHROPIC_MODEL = DEFAULT_MODELS["anthropic"][0]
    OPENAI_MODEL = DEFAULT_MODELS["openai"][0]
    GEMINI_MODEL = DEFAULT_MODELS["gemini"][0]

    CONNECT_TIMEOUT = 5
    READ_TIMEOUT = 45
    MAX_OUTPUT_TOKENS = 1500
    MAX_ROSTER_ROWS = 300
    RETRIES = 1            # extra attempts per model on temporary errors (503/429...)
    RETRY_DELAY = 0.5      # seconds, multiplied by attempt number

    # ----------------------------------------------------------
    # INITIALIZATION
    # ----------------------------------------------------------

    def __init__(self):
        self.last_ok = False            # did the last chat()/ask() succeed?
        self.last_error = ""            # error text of the last failure
        self.last_provider_used = ""    # provider that produced last answer
        self._working_model = {}
        self._key_override = {}
        self._bad_providers = set()     # providers whose key was rejected (401/403)
        # Reuse HTTPS connections instead of reconnecting for every message
        self._session = requests.Session() if REQUESTS_AVAILABLE else None
        self.reload()

    # ==========================================================
    # RELOAD CONFIGURATION
    # ==========================================================

    def reload(self):
        self.config = _load_config()

        self.keys = {}
        for provider in self.PROVIDER_ORDER:
            self.keys[provider] = _clean_key(
                self.config.get(f"{provider}_api_key")
                or os.environ.get(self.ENV_VARS[provider], "")
            )

        # Backward-compatible attributes
        self.anthropic_key = self.keys["anthropic"]
        self.openai_key = self.keys["openai"]
        self.gemini_key = self.keys["gemini"]

        self.preferred = self.config.get("provider", "auto")
        self._working_model = {}
        self._bad_providers = set()

        if self.preferred != "auto" and self._key_for(self.preferred):
            self.provider = self.preferred
        else:
            self.provider = "offline"
            for provider in self.PROVIDER_ORDER:
                if self.keys[provider]:
                    self.provider = provider
                    break

    # ==========================================================
    # KEYS / MODELS
    # ==========================================================

    def _key_for(self, provider):
        return self._key_override.get(provider) or self.keys.get(provider, "")

    def _models_for(self, provider):
        """
        Build the ordered list of candidate model IDs to try.

        Order:
            1. The user's per-provider override from ai_config.json
               (always respected, tried first).
            2. The remembered "working" model from a previous success.
            3. The built-in DEFAULT_MODELS list.

        A remembered working model is only kept at the top if it still
        appears in the candidate set; otherwise it is silently dropped
        so a retired model cannot pin position 0 forever.
        """
        models = []
        custom = str(self.config.get(f"{provider}_model", "") or "").strip()
        if custom:
            models.append(custom)
        working = self._working_model.get(provider)
        if working:
            models.append(working)
        models.extend(self.DEFAULT_MODELS[provider])

        unique = []
        for model in models:
            if model not in unique:
                unique.append(model)

        # Put the known-working model first, but ONLY if it is a real
        # candidate (i.e. also in DEFAULT_MODELS or the user override).
        # This stops a stale remembered ID from blocking everything.
        if working in unique and (
            working in self.DEFAULT_MODELS[provider] or working == custom
        ):
            unique.remove(working)
            unique.insert(0, working)
        return unique

    def _provider_order(self):
        order = []
        if self.provider != "offline":
            order.append(self.provider)
        for provider in self.PROVIDER_ORDER:
            if self._key_for(provider) and provider not in order:
                order.append(provider)
        # Skip providers whose key was rejected this session (unless nothing else is left)
        good = [p for p in order if p not in self._bad_providers]
        return good or order

    # ==========================================================
    # SAVE SETTINGS
    # ==========================================================

    def save_api_key(self, provider, key, set_default=True):
        config = _load_config()
        clean_key = _clean_key(key)
        config[f"{provider}_api_key"] = clean_key
        if clean_key and set_default:
            config["provider"] = provider
        _save_config(config)
        self.reload()

    def save_settings(self, keys, provider="auto"):
        """Save several keys + the preferred provider in one write."""
        config = _load_config()
        for name, key in (keys or {}).items():
            if name in self.PROVIDER_ORDER:
                config[f"{name}_api_key"] = _clean_key(key)
        config["provider"] = (
            provider if provider in self.PROVIDER_ORDER + ["auto"] else "auto"
        )
        _save_config(config)
        self.reload()

    def get_active_keys(self):
        return dict(self.keys)

    # ==========================================================
    # PROVIDER NAME / STATUS
    # ==========================================================

    def get_provider_name(self):
        if self.provider == "offline":
            return "Offline Mode (no API key)"
        model = self._models_for(self.provider)[0]
        label = {
            "anthropic": "Claude",
            "openai": "GPT",
            "gemini": "Gemini",
        }.get(self.provider, "Unknown")
        return f"{label} ({model})"

    def is_online(self):
        return self.provider != "offline" and REQUESTS_AVAILABLE

    # ==========================================================
    # MAIN CHAT FUNCTION
    # ==========================================================

    def chat(self, message, student_data=None, history=None):
        """
        Multi-turn chat with the student roster as context.
        Always returns a string. After the call:
            self.last_ok          -> True if a real AI answered
            self.last_error       -> error details if it failed
        """
        if not REQUESTS_AVAILABLE:
            self.last_ok = False
            self.last_error = "requests library missing"
            return (
                "❌ The requests library is not installed.\n\n"
                "Please run:\npip install requests\n\n"
                + self._offline_reply(message, student_data)
            )

        if not self.is_online():
            self.last_ok = False
            self.last_error = "offline (no API key)"
            return self._offline_reply(message, student_data)

        system = SYSTEM_PROMPT + self._build_context_block(student_data)
        messages = self._normalize_messages(history, message)

        try:
            return self._run(system, messages)
        except Exception as error:
            return (
                "⚠️ The AI request failed:\n\n"
                f"{error}\n\n"
                "Falling back to offline mode for this reply.\n\n"
                + self._offline_reply(message, student_data)
            )

    # ==========================================================
    # ONE-OFF REQUEST (no history, no roster)
    # ==========================================================

    def ask(self, prompt, system=None):
        """
        Single stand-alone request used by Smart Search / Insights.
        Returns the AI text, or RAISES AIError on any failure
        (so callers never mistake an error message for an answer).
        """
        if not REQUESTS_AVAILABLE:
            self.last_ok = False
            raise AIError("requests library is not installed")
        if not self.is_online():
            self.last_ok = False
            raise AIError("offline - no API key configured")
        return self._run(
            system or ASK_SYSTEM_PROMPT,
            [{"role": "user", "content": str(prompt)}]
        )

    # ==========================================================
    # TEST A PROVIDER (used by the Settings dialog)
    # ==========================================================

    def test_connection(self, provider, key=None):
        """Returns (ok: bool, message: str). Does not save anything."""
        if not REQUESTS_AVAILABLE:
            return False, "requests library not installed (pip install requests)"
        key = _clean_key(key) if key is not None else ""
        if key:
            self._key_override[provider] = key
        try:
            if not self._key_for(provider):
                return False, "No API key entered"
            text = self._call_provider(
                provider,
                "Reply with the single word OK.",
                [{"role": "user", "content": "Say OK"}]
            )
            model = self._working_model.get(provider, "")
            return True, f"Working (model: {model})" if model else "Working"
        except Exception as error:
            return False, str(error)
        finally:
            self._key_override.pop(provider, None)

    # ==========================================================
    # PROVIDER DISPATCH WITH FALLBACK
    # ==========================================================

    def _run(self, system, messages):
        """
        Try every provider in self._provider_order() until one answers.

        Any exception (AIError or otherwise) from one provider is recorded
        and the next provider is tried. Only after ALL providers have
        failed do we raise.
        """
        errors = []
        for provider in self._provider_order():
            try:
                text = self._call_provider(provider, system, messages)
                self.last_ok = True
                self.last_error = ""
                self.last_provider_used = provider
                return text
            except Exception as error:
                if getattr(error, "status", None) in (401, 403):
                    self._bad_providers.add(provider)
                errors.append(f"[{provider}] {error}")

        self.last_ok = False
        self.last_error = "\n".join(errors) or "No provider available"
        raise AIError(self.last_error)

    def _call_provider(self, provider, system, messages):
        """
        Try every candidate model for `provider` until one answers.

        Hardened: ANY exception thrown by the provider function is caught
        here (not just AIError / Timeout / ConnectionError), recorded as
        the last error, and the next model is tried. This stops a single
        malformed response (KeyError / JSONDecodeError / SSLError / ...)
        from aborting the entire provider chain and dropping to offline.
        """
        callers = {
            "anthropic": self._chat_anthropic,
            "openai": self._chat_openai,
            "gemini": self._chat_gemini,
        }
        func = callers[provider]
        last_error = None

        for model in self._models_for(provider):
            for attempt in range(self.RETRIES + 1):
                try:
                    text = func(model, system, messages)
                    self._working_model[provider] = model
                    return text
                except AIError as error:
                    last_error = error
                except requests.exceptions.Timeout:
                    # Don't wait through another full timeout;
                    # move on to the next provider.
                    last_error = AIError(f"{provider} request timed out")
                except requests.exceptions.ConnectionError as error:
                    last_error = AIError(
                        f"{provider} connection error - check your internet "
                        f"connection ({str(error)[:150]})",
                        retryable=True
                    )
                except Exception as error:
                    # Catch-all: a malformed response, SSL error, parsing
                    # bug, etc. Treat as non-retryable for THIS model and
                    # move on to the next candidate model.
                    last_error = AIError(
                        f"{provider} ({model}) unexpected error: "
                        f"{type(error).__name__}: {str(error)[:200]}"
                    )

                # Temporary problem (503 overloaded, 429, timeout):
                # wait and retry the SAME model.
                if (last_error.retryable and last_error.status != 429
                        and attempt < self.RETRIES):
                    time.sleep(self.RETRY_DELAY * (attempt + 1))
                    continue
                break

            # Wrong/unavailable model OR still overloaded after retries
            # -> try the next candidate model.
            if last_error and (last_error.model_problem or last_error.retryable):
                # If the model was rejected as bad, drop any stale
                # "remembered working" entry pointing at it.
                if last_error.model_problem:
                    self._working_model.pop(provider, None)
                continue

            # Hard failure for this provider (e.g. 401 bad key, blocked
            # prompt, empty response) - no point trying other models.
            raise last_error

        raise last_error or AIError(f"No usable {provider} model")

    # ==========================================================
    # MESSAGE HELPERS
    # ==========================================================

    @staticmethod
    def _normalize_messages(history, message):
        """
        Make history valid for every provider: only user/assistant roles,
        non-empty text, strictly alternating, starting with 'user', and
        ending with the current user message.
        """
        msgs = []
        for item in (history or [])[-20:]:
            if not isinstance(item, dict):
                continue
            role = item.get("role")
            content = str(item.get("content") or "").strip()
            if role not in ("user", "assistant") or not content:
                continue
            if msgs and msgs[-1]["role"] == role:
                msgs[-1]["content"] += "\n\n" + content
            else:
                msgs.append({"role": role, "content": content})

        while msgs and msgs[0]["role"] != "user":
            msgs.pop(0)

        message = str(message or "").strip() or "(empty message)"
        if msgs and msgs[-1]["role"] == "user":
            msgs[-1]["content"] += "\n\n" + message
        else:
            msgs.append({"role": "user", "content": message})
        return msgs

    def _build_context_block(self, student_data):
        if not student_data:
            return ""
        try:
            trimmed = list(student_data)[:self.MAX_ROSTER_ROWS]
            return (
                "\n\nCURRENT STUDENT ROSTER (JSON, "
                f"{len(trimmed)} of {len(student_data)} students):\n"
                + json.dumps(
                    trimmed, default=str, ensure_ascii=False,
                    separators=(",", ":")
                )
            )
        except Exception:
            return ""

    # ==========================================================
    # ANTHROPIC
    # ==========================================================

    def _chat_anthropic(self, model, system, messages):
        payload = {
            "model": model,
            "max_tokens": self.MAX_OUTPUT_TOKENS,
            "system": system,
            "messages": messages,
        }
        # Less "thinking" before answering = much faster replies
        if model in self.DEFAULT_MODELS["anthropic"]:
            payload["output_config"] = {"effort": "low"}
        if model == "claude-sonnet-5-5":
            payload["thinking"] = {"type": "between_tools"}
        elif model == "claude-haiku-5-5":
            payload["thinking"] = {"type": "disabled"}

        response = self._session.post(
            "https://api.anthropic.com/v1/messages",
            headers={
                "x-api-key": self._key_for("anthropic"),
                "anthropic-version": "2023-06-01",
                "content-type": "application/json",
            },
            json=payload,
            timeout=(self.CONNECT_TIMEOUT, self.READ_TIMEOUT),
        )
        if not response.ok:
            raise _http_error("Anthropic", response)

        data = response.json()
        parts = [
            item.get("text", "")
            for item in data.get("content", [])
            if item.get("type") == "text"
        ]
        text = "\n".join(parts).strip()
        if not text:
            raise AIError("Anthropic returned an empty response")
        return text

    # ==========================================================
    # OPENAI
    # ==========================================================

    def _chat_openai(self, model, system, messages):
        payload = {
            "model": model,
            "messages": [{"role": "system", "content": system}] + messages,
            "max_completion_tokens": self.MAX_OUTPUT_TOKENS,
        }
        response = self._session.post(
            "https://api.openai.com/v1/chat/completions",
            headers={
                "Authorization": f"Bearer {self._key_for('openai')}",
                "Content-Type": "application/json",
            },
            json=payload,
            timeout=(self.CONNECT_TIMEOUT, self.READ_TIMEOUT),
        )
        if not response.ok:
            raise _http_error("OpenAI", response)

        data = response.json()
        try:
            text = (data["choices"][0]["message"]["content"] or "").strip()
        except (KeyError, IndexError, TypeError):
            raise AIError(
                f"OpenAI returned an unexpected response: {str(data)[:200]}"
            )
        if not text:
            raise AIError("OpenAI returned an empty response")
        return text

    # ==========================================================
    # GOOGLE GEMINI
    # ==========================================================

    def _chat_gemini(self, model, system, messages):
        url = (
            "https://generativelanguage.googleapis.com/v1beta/models/"
            f"{model}:generateContent"
        )

        contents = []
        for item in messages:
            contents.append({
                "role": "model" if item["role"] == "assistant" else "user",
                "parts": [{"text": item["content"]}],
            })

        body = {
            "system_instruction": {"parts": [{"text": system}]},
            "contents": contents,
        }
        # 3.6 / 3.8 Flash default to "medium" thinking; "low" is faster
        if model in ("gemini-3.8-flash", "gemini-3.6-flash"):
            body["generationConfig"] = {
                "thinkingConfig": {"thinkingLevel": "low"}
            }

        response = self._session.post(
            url,
            headers={
                "Content-Type": "application/json",
                "x-goog-api-key": self._key_for("gemini"),
            },
            json=body,
            timeout=(self.CONNECT_TIMEOUT, self.READ_TIMEOUT),
        )
        if not response.ok:
            raise _http_error("Gemini", response)

        data = response.json()

        block = (data.get("promptFeedback") or {}).get("blockReason")
        if block:
            raise AIError(f"Gemini blocked the prompt ({block})")

        candidates = data.get("candidates") or []
        if not candidates:
            raise AIError(f"Gemini returned no candidates: {str(data)[:200]}")

        candidate = candidates[0]
        parts = (candidate.get("content") or {}).get("parts") or []
        text = "".join(
            p.get("text", "") for p in parts
            if p.get("text") and not p.get("thought")
        ).strip()

        if not text:
            reason = candidate.get("finishReason", "UNKNOWN")
            raise AIError(f"Gemini returned no text (finishReason: {reason})")
        return text

    # ==========================================================
    # OFFLINE MODE
    # ==========================================================

    def _offline_reply(self, message, student_data):
        msg = message.lower().strip()
        data = student_data or []

        base = (
            "🟡 Offline mode (no AI API key configured).\n\n"
            if not self.is_online() else ""
        )

        def counts(field, default):
            return Counter(s.get(field) or default for s in data)

        if any(w in msg for w in ["summary", "overview", "how many student"]) and data:
            departments = counts("Department", "N/A")
            largest = departments.most_common(1)[0] if departments else ("N/A", 0)
            return (
                base
                + f"📊 You have {len(data)} students across "
                  f"{len(departments)} department(s).\n"
                + f"Largest department: {largest[0]} ({largest[1]} students)."
            )

        if "department" in msg and data:
            lines = [f"• {d}: {c}" for d, c in counts("Department", "N/A").most_common()]
            return base + "🏢 Department breakdown:\n" + "\n".join(lines)

        if "blood" in msg and data:
            lines = [f"• {b}: {c}" for b, c in counts("BloodGroup", "Not specified").most_common()]
            return base + "🩸 Blood group distribution:\n" + "\n".join(lines)

        if ("gender" in msg or "male" in msg or "female" in msg) and data:
            lines = [f"• {g}: {c}" for g, c in counts("Gender", "Not specified").most_common()]
            return base + "⚧ Gender breakdown:\n" + "\n".join(lines)

        if ("find" in msg or "search" in msg or "who is" in msg) and data:
            for student in data:
                name = (student.get("Name") or "").lower()
                if not name:
                    continue
                if name in msg or (name.split() and name.split()[0] in msg):
                    return (
                        base
                        + f"👤 Found: {student.get('Name')} — "
                          f"{student.get('Department')}, "
                          f"{student.get('Phone') or 'no phone'}, "
                          f"{student.get('Email') or 'no email'}"
                    )

        return (
            base
            + "I can only do a few basic student lookups right now "
              "(summary / departments / blood groups / gender / "
              "\"find <name>\").\n\n"
            + "To unlock the full AI assistant, go to ⚙️ Settings in the "
              "AI tab and add an API key."
        )


# ==============================================================
# SINGLETON INSTANCE
# ==============================================================

_service_instance = None


def get_ai_service():
    global _service_instance
    if _service_instance is None:
        _service_instance = AIService()
    return _service_instance

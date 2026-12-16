# Run once from the folder that holds ai_service.py:  python speed_fix.py
import shutil
src='ai_service.py'
s=open(src,encoding='utf-8',newline='').read()
nl='\r\n' if '\r\n' in s else '\n'
s=s.replace('\r\n','\n')
def rep(a,b):
    global s
    assert s.count(a)==1,a
    s=s.replace(a,b)

rep('''    CONNECT_TIMEOUT = 10
    READ_TIMEOUT = 90''','''    CONNECT_TIMEOUT = 5
    READ_TIMEOUT = 45''')
rep('''    RETRIES = 2            # extra''','''    RETRIES = 1            # extra''')
rep('RETRY_DELAY = 1.5 ','RETRY_DELAY = 0.5 ')
rep('''        self._bad_providers = set()     # providers whose key was rejected (401/403)
        self.reload()''','''        self._bad_providers = set()     # providers whose key was rejected (401/403)
        # Reuse HTTPS connections instead of reconnecting for every message
        self._session = requests.Session() if REQUESTS_AVAILABLE else None
        self.reload()''')
assert s.count('requests.post(')==3
s=s.replace('requests.post(','self._session.post(')

# timeouts: go straight to the next provider
rep('''                    last_error = AIError(
                        f"{provider} request timed out", retryable=True
                    )''','''                    # Don't wait through another full timeout;
                    # move on to the next provider.
                    last_error = AIError(f"{provider} request timed out")''')
# rate limit: don't sleep and hit the same model again
rep('if last_error.retryable and attempt < self.RETRIES:','''if (last_error.retryable and last_error.status != 429
                        and attempt < self.RETRIES):''')

# Anthropic: low effort, no up-front thinking
rep('''        response = self._session.post(
            "https://api.anthropic.com/v1/messages",''','''        payload = {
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
            "https://api.anthropic.com/v1/messages",''')
rep('''            json={
                "model": model,
                "max_tokens": self.MAX_OUTPUT_TOKENS,
                "system": system,
                "messages": messages,
            },''','''            json=payload,''')

# OpenAI: one token parameter only
a=s.index('        # Some OpenAI models accept'); b=s.index('        payload = {',a)
s=s[:a]+s[b:]
rep('''            "max_tokens": self.MAX_OUTPUT_TOKENS,
        }
        response''','''        }
        response''')

# Gemini thinking level
rep('''        response = self._session.post(
            url,''','''        body = {
            "system_instruction": {"parts": [{"text": system}]},
            "contents": contents,
        }
        # 3.6 / 3.8 Flash default to "medium" thinking; "low" is faster
        if model in ("gemini-3.8-flash", "gemini-3.6-flash"):
            body["generationConfig"] = {
                "thinkingConfig": {"thinkingLevel": "low"}
            }

        response = self._session.post(
            url,''')
rep('''            json={
                "system_instruction": {"parts": [{"text": system}]},
                "contents": contents,
            },''','''            json=body,''')
shutil.copy(src,src+'.bak')
open(src,'w',encoding='utf-8',newline='').write(s.replace('\n',nl))
print('Done. Original saved as ai_service.py.bak')

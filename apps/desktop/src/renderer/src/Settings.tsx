import { useEffect, useState } from 'react';
import {
  AI_SERVICES,
  type AiProvider,
  type AiService,
  type AiSettings,
  type AiSettingsUpdate,
  type AiSignInService,
} from '../../shared/ai';

const message = (e: unknown) =>
  (e instanceof Error ? e.message : String(e)).replace(
    /^Error invoking remote method '[^']+': (Error: )?/,
    '',
  );

/** Settings on Home: the assistant's provider, key and models. */
export function Settings() {
  const api = window.workdeck;
  const [settings, setSettings] = useState<AiSettings>();
  const [key, setKey] = useState('');
  const [status, setStatus] = useState<string>();

  useEffect(() => {
    void api.aiSettings().then(setSettings);
  }, [api]);

  const update = async (change: AiSettingsUpdate, done?: string) => {
    try {
      setSettings(await api.updateAiSettings(change));
      setStatus(done);
    } catch (e) {
      setStatus(message(e));
    }
  };

  const test = async () => {
    setStatus('Testing…');
    try {
      const reply = await api.askAssistant({
        app: 'writer',
        context: '',
        messages: [{ role: 'user', content: 'Fix the spelling: Helo wrld' }],
      });
      setStatus(`It works. Asked to fix “Helo wrld”, it answered: “${reply}”`);
    } catch (e) {
      setStatus(message(e));
    }
  };

  const signIn = async (service: AiSignInService) => {
    const name = AI_SERVICES[service].label;
    try {
      const { userCode } = await api.startAiSignIn(service);
      setStatus(
        userCode
          ? `Enter the code ${userCode} on the GitHub page that opened (it is copied). Waiting…`
          : `Finish signing in to ${name} in your browser. Waiting…`,
      );
      setSettings(await api.finishAiSignIn());
      setStatus(`Signed in to ${name}.`);
    } catch (e) {
      setStatus(message(e));
    }
  };

  if (!settings) return null;
  const choice = (provider: AiProvider, label: string, detail: string) => (
    <label className="settings__choice">
      <input
        type="radio"
        name="ai-provider"
        checked={settings.provider === provider}
        onChange={() => void update({ provider })}
      />
      <span>
        <strong>{label}</strong>
        <small>{detail}</small>
      </span>
    </label>
  );

  return (
    <section className="settings" aria-labelledby="ai-heading">
      <h2 id="ai-heading">Assistant</h2>
      <p>
        The assistant can rewrite, shorten, correct and summarize text in Writer. It is off until
        you choose where it runs. Nothing is sent anywhere until you ask it for something.
      </p>
      <fieldset>
        <legend>Where the assistant runs</legend>
        {choice('off', 'Off', 'No assistant.')}
        {choice(
          'claude',
          'Claude (Anthropic)',
          'Text you send goes to Anthropic, using your own API key.',
        )}
        {choice(
          'ollama',
          'Ollama on this computer',
          'Text stays on this computer. Install Ollama and a model first.',
        )}
        {choice(
          'openai',
          'Another AI service',
          'OpenAI, Gemini, DeepSeek, Qwen, OpenRouter, GitHub Models, LM Studio or another server with the OpenAI API.',
        )}
      </fieldset>

      {settings.provider === 'claude' && (
        <div className="settings__group">
          <label>
            API key
            <input
              type="password"
              autoComplete="off"
              placeholder={
                settings.hasKey ? 'Saved (hidden). Paste a new key to replace it.' : 'sk-ant-…'
              }
              value={key}
              onChange={(e) => setKey(e.target.value)}
            />
          </label>
          <div className="settings__row">
            <button
              disabled={!key.trim()}
              onClick={() =>
                void update({ apiKey: key }, 'Key saved, encrypted on this computer.').then(() =>
                  setKey(''),
                )
              }
            >
              Save key
            </button>
            {settings.hasKey && (
              <button onClick={() => void update({ apiKey: '' }, 'Key removed.')}>
                Remove key
              </button>
            )}
          </div>
          <label>
            Model
            <input
              value={settings.claudeModel}
              onChange={(e) => setSettings({ ...settings, claudeModel: e.target.value })}
              onBlur={(e) =>
                void update({ claudeModel: e.target.value.trim() || 'claude-opus-5-5' })
              }
            />
          </label>
        </div>
      )}

      {settings.provider === 'ollama' && (
        <div className="settings__group">
          <label>
            Server
            <input
              value={settings.ollamaUrl}
              onChange={(e) => setSettings({ ...settings, ollamaUrl: e.target.value })}
              onBlur={(e) =>
                void update({ ollamaUrl: e.target.value.trim() || 'http://localhost:11434' })
              }
            />
          </label>
          <label>
            Model
            <input
              value={settings.ollamaModel}
              onChange={(e) => setSettings({ ...settings, ollamaModel: e.target.value })}
              onBlur={(e) => void update({ ollamaModel: e.target.value.trim() || 'llama3.2' })}
            />
          </label>
        </div>
      )}

      {settings.provider === 'openai' && (
        <div className="settings__group">
          <label>
            Service
            <select
              value={settings.service}
              onChange={(e) => void update({ service: e.target.value as AiService })}
            >
              {Object.entries(AI_SERVICES).map(([id, s]) => (
                <option key={id} value={id}>
                  {s.label}
                </option>
              ))}
            </select>
          </label>
          {settings.signIn.includes(settings.service as AiSignInService) && (
            <div className="settings__row">
              <button onClick={() => void signIn(settings.service as AiSignInService)}>
                {settings.hasServiceKey ? 'Sign in again' : 'Sign in'} with{' '}
                {AI_SERVICES[settings.service].label}
              </button>
            </div>
          )}
          <label>
            {settings.signIn.includes(settings.service as AiSignInService)
              ? 'Or use an API key'
              : 'API key'}
            <input
              type="password"
              autoComplete="off"
              placeholder={
                settings.hasServiceKey
                  ? 'Saved (hidden). Paste a new key to replace it.'
                  : AI_SERVICES[settings.service].needsKey
                    ? ''
                    : 'Only if the server needs one'
              }
              value={key}
              onChange={(e) => setKey(e.target.value)}
            />
          </label>
          <div className="settings__row">
            <button
              disabled={!key.trim()}
              onClick={() =>
                void update({ serviceKey: key }, 'Key saved, encrypted on this computer.').then(
                  () => setKey(''),
                )
              }
            >
              Save key
            </button>
            {settings.hasServiceKey && (
              <button onClick={() => void update({ serviceKey: '' }, 'Signed out.')}>
                Sign out
              </button>
            )}
          </div>
          <label>
            Server
            <input
              value={settings.serviceUrl}
              onChange={(e) => setSettings({ ...settings, serviceUrl: e.target.value })}
              onBlur={(e) => void update({ serviceUrl: e.target.value.trim() })}
            />
          </label>
          <label>
            Model
            <input
              value={settings.serviceModel}
              onChange={(e) => setSettings({ ...settings, serviceModel: e.target.value })}
              onBlur={(e) => void update({ serviceModel: e.target.value.trim() })}
            />
          </label>
        </div>
      )}

      {settings.provider !== 'off' && (
        <div className="settings__row">
          <button onClick={() => void test()}>Test the assistant</button>
        </div>
      )}
      {status && (
        <p className="settings__status" role="status">
          {status}
        </p>
      )}
    </section>
  );
}

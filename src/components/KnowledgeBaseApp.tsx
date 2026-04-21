"use client";

import { useEffect, useState } from "react";
import { initializeLocalKnowledgeApp } from "../lib/localKnowledgeApp";

type Theme = "light" | "dark";

export function KnowledgeBaseApp() {
  const [theme, setTheme] = useState<Theme | null>(null);

  useEffect(() => {
    initializeLocalKnowledgeApp();
  }, []);

  useEffect(() => {
    const storedTheme = localStorage.getItem("lk.theme");
    const preferredTheme = window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light";
    setTheme(storedTheme === "dark" || storedTheme === "light" ? storedTheme : preferredTheme);
  }, []);

  useEffect(() => {
    if (!theme) return;
    document.documentElement.dataset.theme = theme;
    localStorage.setItem("lk.theme", theme);
  }, [theme]);

  const currentTheme = theme || "light";
  const nextTheme = currentTheme === "dark" ? "light" : "dark";

  return (
    <>
      <main className="shell">
        <header className="topbar">
          <div>
            <p className="eyebrow">Backend embeddings</p>
            <h1>Knowledge Base Builder</h1>
            <p className="subtle">
              Create a backend knowledge base, extract and chunk files in the browser, upload a chunks JSON
              document, then chat with retrieved context.
            </p>
          </div>
          <div className="topbar-actions">
            <button
              className="secondary theme-toggle"
              type="button"
              onClick={() => setTheme(nextTheme)}
              aria-label={`Switch to ${nextTheme} theme`}
            >
              {currentTheme === "dark" ? "Light" : "Dark"}
            </button>
            <div className="model-pill">
              <span>Embedding</span>
              <strong>text-embedding-3-small</strong>
            </div>
          </div>
        </header>

        <section className="panel">
          <div className="section-title">
            <h2>Connection</h2>
            <button id="checkAuthButton" type="button">Check Auth</button>
          </div>
          <div className="grid two">
            <label>
              Backend URL
              <input id="backendUrlInput" defaultValue="http://localhost:3011" placeholder="http://localhost:3011" />
            </label>
            <label>
              Tenant ID
              <input id="tenantIdInput" placeholder="tenant uuid" />
            </label>
          </div>
          <label>
            Token
            <textarea id="tokenInput" rows={3} placeholder="Paste JWT or Bearer token" />
          </label>
          <div className="grid three">
            <label>
              Responses Model
              <input id="responseModelInput" defaultValue="gpt-4.1" />
            </label>
            <label>
              Max Retrieved Chunks
              <input id="maxChunksInput" type="number" min="1" max="50" defaultValue="5" />
            </label>
            <label>
              Score Threshold
              <input id="scoreThresholdInput" type="number" step="0.01" min="-1" max="1" defaultValue="0" />
            </label>
          </div>
        </section>

        <section className="panel">
          <div className="section-title">
            <h2>Knowledge Bases</h2>
            <button id="refreshKnowledgeButton" type="button">Refresh</button>
          </div>
          <div className="grid two">
            <label>
              Name
              <input id="knowledgeNameInput" placeholder="Project handbook" />
            </label>
            <label>
              Visibility
              <select id="visibilityInput" defaultValue="private">
                <option value="private">Private</option>
                <option value="tenant">Tenant</option>
                <option value="division">Division</option>
                <option value="sub_division">Sub-division</option>
              </select>
            </label>
          </div>
          <div className="grid two">
            <label>
              Division ID
              <input id="divisionIdInput" placeholder="Required for division visibility" />
            </label>
            <label>
              Sub-division ID
              <input id="subDivisionIdInput" placeholder="Required for sub-division visibility" />
            </label>
          </div>
          <label>
            Description
            <input id="knowledgeDescriptionInput" placeholder="Optional description" />
          </label>
          <div className="actions">
            <button id="createKnowledgeButton" type="button">Create Knowledge Base</button>
          </div>

          <div className="split">
            <div>
              <h3>Accessible Knowledge Bases</h3>
              <div id="knowledgeList" className="list empty">No knowledge bases loaded.</div>
            </div>
            <div>
              <h3>Selected</h3>
              <div id="selectedKnowledge" className="selected-box">Select or create a knowledge base.</div>
              <div className="actions wrap">
                <label className="file-button">
                  Select Files
                  <input
                    id="rawFileInput"
                    type="file"
                    accept=".txt,.text,.md,.markdown,.mdx,.json,.jsonl,.csv,.tsv,.pdf,.docx,.docm,.xlsx,.xlsm,.pptx,.pptm,.js,.jsx,.mjs,.cjs,.ts,.tsx,.py,.rb,.php,.java,.kt,.kts,.scala,.groovy,.c,.h,.cpp,.cc,.cxx,.hpp,.cs,.go,.rs,.swift,.m,.mm,.sh,.bash,.zsh,.fish,.ps1,.bat,.cmd,.sql,.graphql,.gql,.html,.htm,.xml,.xsd,.xsl,.svg,.css,.scss,.sass,.less,.yml,.yaml,.toml,.ini,.env,.properties,.vue,.svelte,.astro,.tex,.log,text/*,application/json,text/csv,application/pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document,application/vnd.ms-word.document.macroEnabled.12,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel.sheet.macroEnabled.12,application/vnd.openxmlformats-officedocument.presentationml.presentation,application/vnd.ms-powerpoint.presentation.macroEnabled.12"
                    multiple
                  />
                </label>
                <label className="file-button secondary">
                  Upload Chunks JSON
                  <input id="jsonFileInput" type="file" accept=".json,application/json" multiple />
                </label>
              </div>
              <div className="raw-selection-box">
                <div className="raw-selection-head">
                  <span>Selected Files</span>
                  <span id="rawSelectionSummary" className="raw-selection-summary">No files selected.</span>
                </div>
                <div id="rawSelectionList" className="raw-selection-list empty">No files selected.</div>
              </div>
              <div id="uploadRawActions" className="actions raw-upload-actions" hidden>
                <button id="uploadRawButton" type="button">Upload Selected Files</button>
              </div>
              <p className="subtle">
                Raw upload batches are capped at 8 MB total so browser-side extraction stays responsive. Uploaded
                chunks are stored by the backend as a JSON document.
              </p>
            </div>
          </div>
        </section>

        <section className="panel">
          <div className="section-title">
            <h2>Chat</h2>
            <button id="startChatButton" type="button">Start Chat</button>
          </div>
          <div className="grid two">
            <label>
              Conversation ID
              <input id="conversationIdInput" placeholder="Created automatically or paste existing id" />
            </label>
            <label>
              Active Knowledge Base
              <input id="activeKnowledgeInput" readOnly placeholder="Select a knowledge base" />
            </label>
          </div>
          <label>
            Question
            <textarea id="questionInput" rows={4} placeholder="Ask something about the uploaded knowledge base" />
          </label>
          <div className="actions">
            <button id="sendQuestionButton" type="button">Send Question</button>
          </div>
          <div id="chatOutput" className="chat-output" />
        </section>

        <section className="panel">
          <div className="section-title">
            <h2>Status</h2>
            <button id="clearLogButton" type="button" className="secondary">Clear</button>
          </div>
          <pre id="logOutput" className="log" />
        </section>
      </main>

      <div id="busyOverlay" className="busy-overlay" hidden>
        <div className="busy-card" role="status" aria-live="polite" aria-atomic="true">
          <div className="busy-head">
            <div className="busy-spinner" aria-hidden="true" />
            <div>
              <p className="busy-eyebrow">In Progress</p>
              <h2 id="busyTitle" className="busy-title">Working</h2>
              <p id="busyDetail" className="busy-detail">Preparing request...</p>
            </div>
          </div>
          <div id="busyProgress" className="busy-progress" hidden>
            <div className="busy-progress-row">
              <span id="busyProgressLabel" className="busy-progress-label">Progress</span>
              <span id="busyProgressValue" className="busy-progress-value">0%</span>
            </div>
            <div className="busy-progress-track" aria-hidden="true">
              <div id="busyProgressBar" className="busy-progress-bar" />
            </div>
          </div>
          <div id="busySteps" className="busy-steps" />
        </div>
      </div>
    </>
  );
}

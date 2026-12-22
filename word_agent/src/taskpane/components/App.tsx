import * as React from "react";
import { useEffect, useRef, useState } from "react";
import ReactMarkdown from "react-markdown";
import remarkGfm from "remark-gfm";
import {
  Button,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  Text,
  Textarea,
  Slider,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import {
  runOfficeAgent,
  type AgentRunSettings,
  type AgentHost,
  type AgentConversationMessage,
  type PendingOfficeAction,
} from "../office-agent";

interface AppProps {
  title: string;
  host?: AgentHost;
}

const CHAT_STORAGE_KEY = "word-agent-chat-v1";

function readStoredConversation(storageKey: string): AgentConversationMessage[] {
  try {
    const stored = window.sessionStorage.getItem(storageKey);
    if (!stored) return [];
    const parsed: unknown = JSON.parse(stored);
    if (!Array.isArray(parsed)) return [];
    return parsed.filter(
      (message): message is AgentConversationMessage =>
        typeof message === "object" &&
        message !== null &&
        "role" in message &&
        (message.role === "user" || message.role === "assistant") &&
        "content" in message &&
        typeof message.content === "string"
    );
  } catch {
    return [];
  }
}

const useStyles = makeStyles({
  root: {
    boxSizing: "border-box",
    display: "flex",
    flexDirection: "column",
    height: "100vh",
    maxHeight: "100vh",
    minHeight: 0,
    color: tokens.colorNeutralForeground1,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  topBar: {
    boxSizing: "border-box",
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    gap: "10px",
    minHeight: "56px",
    padding: "8px 14px",
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  brand: {
    display: "flex",
    alignItems: "center",
    gap: "9px",
    minWidth: 0,
  },
  brandMark: {
    display: "grid",
    placeItems: "center",
    width: "30px",
    height: "30px",
    flex: "0 0 auto",
    borderRadius: tokens.borderRadiusCircular,
    backgroundColor: tokens.colorBrandBackground,
    color: tokens.colorNeutralForegroundOnBrand,
    fontSize: "17px",
    fontWeight: tokens.fontWeightBold,
  },
  title: {
    overflow: "hidden",
    textOverflow: "ellipsis",
    whiteSpace: "nowrap",
    fontSize: tokens.fontSizeBase400,
    fontWeight: tokens.fontWeightSemibold,
  },
  modelName: {
    overflow: "hidden",
    textOverflow: "ellipsis",
    whiteSpace: "nowrap",
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase100,
  },
  brandText: {
    display: "flex",
    flexDirection: "column",
    minWidth: 0,
  },
  conversation: {
    boxSizing: "border-box",
    display: "flex",
    flex: "1 1 auto",
    flexDirection: "column",
    gap: "18px",
    minHeight: 0,
    overflowY: "auto",
    padding: "18px 14px 24px",
  },
  emptyState: {
    display: "flex",
    flex: 1,
    flexDirection: "column",
    alignItems: "center",
    justifyContent: "center",
    gap: "10px",
    padding: "18px",
    textAlign: "center",
    color: tokens.colorNeutralForeground2,
  },
  emptyTitle: {
    margin: 0,
    color: tokens.colorNeutralForeground1,
    fontSize: tokens.fontSizeBase500,
    fontWeight: tokens.fontWeightSemibold,
  },
  messageRow: {
    display: "flex",
    flexDirection: "column",
    gap: "5px",
    width: "100%",
  },
  userRow: {
    alignItems: "flex-end",
  },
  assistantRow: {
    alignItems: "flex-start",
  },
  speaker: {
    padding: "0 4px",
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase200,
    fontWeight: tokens.fontWeightSemibold,
  },
  userBubble: {
    boxSizing: "border-box",
    maxWidth: "92%",
    padding: "10px 13px",
    borderRadius: "16px 16px 4px 16px",
    backgroundColor: tokens.colorNeutralBackground3,
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
    lineHeight: tokens.lineHeightBase400,
  },
  assistantBubble: {
    boxSizing: "border-box",
    maxWidth: "100%",
    padding: "2px 4px",
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
    lineHeight: tokens.lineHeightBase400,
  },
  markdownParagraph: {
    marginTop: 0,
    marginBottom: "10px",
    "&:last-child": { marginBottom: 0 },
  },
  markdownHeading: {
    marginTop: "16px",
    marginBottom: "8px",
    fontWeight: tokens.fontWeightSemibold,
    lineHeight: tokens.lineHeightBase400,
  },
  markdownList: {
    marginTop: "6px",
    marginBottom: "10px",
    paddingLeft: "24px",
  },
  markdownStrong: {
    fontWeight: tokens.fontWeightBold,
  },
  markdownQuote: {
    margin: "8px 0",
    paddingLeft: "12px",
    borderLeft: `3px solid ${tokens.colorNeutralStroke1}`,
    color: tokens.colorNeutralForeground2,
  },
  markdownCode: {
    padding: "1px 4px",
    borderRadius: tokens.borderRadiusSmall,
    backgroundColor: tokens.colorNeutralBackground3,
    fontFamily: tokens.fontFamilyMonospace,
    fontSize: "0.92em",
  },
  markdownPre: {
    boxSizing: "border-box",
    maxWidth: "100%",
    overflowX: "auto",
    padding: "10px",
    borderRadius: tokens.borderRadiusMedium,
    backgroundColor: tokens.colorNeutralBackground3,
  },
  tableScroll: {
    width: "100%",
    overflowX: "auto",
    marginTop: "10px",
    marginBottom: "12px",
  },
  markdownTable: {
    width: "100%",
    borderCollapse: "collapse",
  },
  markdownCell: {
    padding: "6px 8px",
    border: `1px solid ${tokens.colorNeutralStroke2}`,
    textAlign: "left",
    verticalAlign: "top",
  },
  markdownHeaderCell: {
    backgroundColor: tokens.colorNeutralBackground3,
    fontWeight: tokens.fontWeightSemibold,
  },
  status: {
    flex: "0 0 auto",
    padding: "0 16px 8px",
    color: tokens.colorNeutralForeground2,
    fontSize: tokens.fontSizeBase200,
  },
  error: {
    flex: "0 0 auto",
    margin: "0 14px 8px",
    color: tokens.colorPaletteRedForeground1,
    fontSize: tokens.fontSizeBase300,
  },
  composer: {
    boxSizing: "border-box",
    display: "flex",
    flexDirection: "column",
    gap: "8px",
    flex: "0 0 auto",
    padding: "10px 12px 14px",
    borderTop: `1px solid ${tokens.colorNeutralStroke2}`,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  composeBox: {
    boxSizing: "border-box",
    display: "flex",
    alignItems: "flex-end",
    gap: "8px",
    padding: "7px",
    border: `1px solid ${tokens.colorNeutralStroke1}`,
    borderRadius: "18px",
    backgroundColor: tokens.colorNeutralBackground1,
    boxShadow: tokens.shadow2,
  },
  input: {
    boxSizing: "border-box",
    flex: "1 1 auto",
    minWidth: 0,
    minHeight: "42px",
    maxHeight: "150px",
    overflowY: "auto",
    border: "none",
    backgroundColor: "transparent",
    boxShadow: "none",
    "&::after": {
      display: "none",
    },
  },
  sendButton: {
    flex: "0 0 auto",
    minWidth: "40px",
    width: "40px",
    height: "40px",
    borderRadius: tokens.borderRadiusCircular,
  },
  stopButton: {
    flex: "0 0 auto",
    minWidth: "62px",
    height: "40px",
    borderRadius: tokens.borderRadiusCircular,
  },
  composerHint: {
    padding: "0 4px",
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase100,
    textAlign: "center",
  },
  settings: {
    display: "flex",
    flexDirection: "column",
    gap: "6px",
    padding: "0 5px",
  },
  settingRow: {
    display: "grid",
    gridTemplateColumns: "94px 1fr 42px",
    alignItems: "center",
    gap: "7px",
    color: tokens.colorNeutralForeground2,
    fontSize: tokens.fontSizeBase200,
  },
  settingValue: {
    textAlign: "right",
    fontVariantNumeric: "tabular-nums",
    color: tokens.colorNeutralForeground1,
  },
  slider: {
    minWidth: 0,
  },
  sessionBanner: {
    boxSizing: "border-box",
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    gap: "8px",
    padding: "7px 12px",
    backgroundColor: tokens.colorPaletteYellowBackground1,
    color: tokens.colorNeutralForeground1,
    fontSize: tokens.fontSizeBase200,
  },
  approvalPreview: {
    maxHeight: "220px",
    overflowY: "auto",
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
  },
});

function describeAction(action: PendingOfficeAction, hostName = "Word"): string {
  if (hostName !== "Word") return action.preview;
  const args = action.arguments;
  if (action.name === "replace_selection") {
    return `${action.preview}\n\nReplace with:\n${
      args.text === "" ? "(empty text; this deletes the selection)" : String(args.text ?? "")
    }`;
  }
  if (action.name === "replace_text") {
    return `${action.preview}\n\nReplace with:\n${
      args.replacement_text === ""
        ? "(empty text; this deletes each matching phrase)"
        : String(args.replacement_text ?? "")
    }`;
  }
  if (action.name === "insert_text") {
    const target = action.preview === "Review the requested insertion location and text."
      ? `Insert at ${String(args.location ?? "the requested location")}`
      : action.preview;
    return `${target}\n\nInsert text:\n${String(args.text ?? "")}`;
  }
  if (action.name === "insert_table") {
    return action.preview;
  }
  return action.preview;
}

const App: React.FC<AppProps> = ({ title, host }) => {
  const storageKey = host?.name === "Outlook" ? undefined
    : host?.name === "PowerPoint" ? "powerpoint-agent-chat-v1" : CHAT_STORAGE_KEY;
  const emptyState = host?.name === "Outlook"
    ? {
        title: "Work with this email",
        description: host.writes.size
          ? "Ask about the draft or propose a change to its subject or body."
          : "Ask for a summary or details from the open message.",
      }
    : host?.name === "PowerPoint"
      ? { title: "Work with the selected slide", description: "Ask for a summary of the current slide or a rewrite of a text box." }
      : {
          title: "Work with your Word document",
          description: "Ask a question or describe a change. The agent can inspect the open document and insert native Word tables at your cursor.",
        };
  const agentLabel = host ? host.name + " agent" : "Word agent";
  const styles = useStyles();
  const [draft, setDraft] = useState("");
  const [conversation, setConversation] = useState<AgentConversationMessage[]>(() => storageKey ? readStoredConversation(storageKey) : []);
  const [error, setError] = useState("");
  const [status, setStatus] = useState("");
  const [isRunning, setIsRunning] = useState(false);
  const [elapsedSeconds, setElapsedSeconds] = useState(0);
  const [pendingAction, setPendingAction] = useState<PendingOfficeAction | null>(null);
  const [allowAllEdits, setAllowAllEdits] = useState(false);
  const [provider, setProvider] = useState("ollama");
  const [modelName, setModelName] = useState("Loading model…");
  const [contextLength, setContextLength] = useState(20480);
  const [reasoningEffort, setReasoningEffort] = useState<AgentRunSettings["reasoningEffort"]>("medium");
  const approvalResolver = useRef<((approved: boolean) => void) | null>(null);
  const abortController = useRef<AbortController | null>(null);
  const allowAllEditsRef = useRef(false);
  const endOfConversation = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    let mounted = true;
    fetch("/api/config")
      .then((response) => (response.ok ? response.json() : Promise.reject(new Error("Config unavailable"))))
      .then((config: { model?: string; provider?: string; default_num_ctx?: number }) => {
        if (!mounted) return;
        if (config.model) setModelName(config.model);
        if (config.provider) setProvider(config.provider);
        if (typeof config.default_num_ctx === "number") setContextLength(config.default_num_ctx);
      })
      .catch(() => {
        if (mounted) setModelName("Model configuration unavailable");
      });
    return () => { mounted = false; };
  }, []);

  useEffect(() => {
    endOfConversation.current?.scrollIntoView({ behavior: "smooth", block: "end" });
  }, [conversation.length, status, isRunning]);

  useEffect(() => {
    if (!isRunning) {
      setElapsedSeconds(0);
      return undefined;
    }
    const startedAt = Date.now();
    const timer = window.setInterval(() => {
      setElapsedSeconds(Math.floor((Date.now() - startedAt) / 1000));
    }, 1000);
    return () => window.clearInterval(timer);
  }, [isRunning]);

  useEffect(() => {
    if (!storageKey) return;
    try {
      window.sessionStorage.setItem(storageKey, JSON.stringify(conversation));
    } catch {
      // Keep the live conversation usable if session storage is unavailable or full.
    }
  }, [conversation, storageKey]);

  const confirmAction = (action: PendingOfficeAction): Promise<boolean> => {
    if (allowAllEditsRef.current) return Promise.resolve(true);
    return new Promise((resolve) => {
      approvalResolver.current = resolve;
      setPendingAction(action);
    });
  };

  const resolveApproval = (approved: boolean) => {
    const resolve = approvalResolver.current;
    approvalResolver.current = null;
    setPendingAction(null);
    resolve?.(approved);
  };

  const enableSessionApproval = () => {
    allowAllEditsRef.current = true;
    setAllowAllEdits(true);
    resolveApproval(true);
  };

  const disableSessionApproval = () => {
    allowAllEditsRef.current = false;
    setAllowAllEdits(false);
  };

  const handleSend = async () => {
    const task = draft.trim();
    if (!task || isRunning) return;
    const previousConversation = conversation;
    setDraft("");
    setError("");
    setConversation((current) => [...current, { role: "user", content: task }]);
    setIsRunning(true);
    setStatus("Starting the agent...");
    const controller = new AbortController();
    abortController.current = controller;
    try {
      const answer = await runOfficeAgent(
        task,
        {
          onStatus: setStatus,
          confirmAction,
          isSessionApprovalEnabled: () => allowAllEditsRef.current,
        },
        previousConversation,
        { numCtx: contextLength, reasoningEffort },
        controller.signal,
        host
      );
      setConversation((current) => [...current, { role: "assistant", content: answer }]);
    } catch (caughtError) {
      if (controller.signal.aborted) {
        setError("");
        setConversation((current) => [...current, { role: "assistant", content: "Generation stopped.", localNotice: true }]);
        return;
      }
      const message = caughtError instanceof Error ? caughtError.message : String(caughtError);
      setError(message);
      setConversation((current) => [
        ...current,
        { role: "assistant", content: `I couldn't finish that request. ${message}`, localNotice: true },
      ]);
    } finally {
      if (abortController.current === controller) abortController.current = null;
      setStatus("");
      setIsRunning(false);
    }
  };

  const stopGeneration = () => {
    const controller = abortController.current;
    if (!controller) return;
    setStatus("Stopping generation…");
    controller.abort();
    // A pending approval is part of the agent run; decline it when stopping.
    if (approvalResolver.current) resolveApproval(false);
  };

  const startNewChat = () => {
    if (isRunning) return;
    setConversation([]);
    setError("");
    setStatus("");
    setDraft("");
  };

  return (
    <div className={styles.root}>
      <header className={styles.topBar}>
        <div className={styles.brand}>
          <span className={styles.brandMark} aria-hidden="true">✦</span>
          <div className={styles.brandText}>
            <Text className={styles.title}>{title || agentLabel}</Text>
            <Text className={styles.modelName} title={modelName}>{modelName}</Text>
          </div>
        </div>
        <Button appearance="subtle" size="small" onClick={startNewChat} disabled={isRunning}>
          New chat
        </Button>
      </header>

      {allowAllEdits && (
        <div className={styles.sessionBanner} role="status">
          <span>Automatic edits are allowed for this pane session.</span>
          <Button appearance="subtle" size="small" onClick={disableSessionApproval}>
            Turn off
          </Button>
        </div>
      )}

      <main className={styles.conversation} aria-live="polite" aria-label="Conversation">
        {conversation.length === 0 ? (
          <div className={styles.emptyState}>
            <span className={styles.brandMark} aria-hidden="true">✦</span>
            <h2 className={styles.emptyTitle}>{emptyState.title}</h2>
            <Text>{emptyState.description}</Text>
          </div>
        ) : (
          conversation.map((message, index) => (
            <article
              className={`${styles.messageRow} ${message.role === "user" ? styles.userRow : styles.assistantRow}`}
              key={`${index}-${message.role}`}
            >
              <span className={styles.speaker}>{message.role === "user" ? "You" : agentLabel}</span>
              <div className={message.role === "user" ? styles.userBubble : styles.assistantBubble}>
                {message.role === "assistant" ? (
                  <ReactMarkdown
                    remarkPlugins={[remarkGfm]}
                    components={{
                      p: ({ children }) => <p className={styles.markdownParagraph}>{children}</p>,
                      h1: ({ children }) => <h1 className={styles.markdownHeading}>{children}</h1>,
                      h2: ({ children }) => <h2 className={styles.markdownHeading}>{children}</h2>,
                      h3: ({ children }) => <h3 className={styles.markdownHeading}>{children}</h3>,
                      h4: ({ children }) => <h4 className={styles.markdownHeading}>{children}</h4>,
                      h5: ({ children }) => <h5 className={styles.markdownHeading}>{children}</h5>,
                      h6: ({ children }) => <h6 className={styles.markdownHeading}>{children}</h6>,
                      ul: ({ children }) => <ul className={styles.markdownList}>{children}</ul>,
                      ol: ({ children }) => <ol className={styles.markdownList}>{children}</ol>,
                      strong: ({ children }) => <strong className={styles.markdownStrong}>{children}</strong>,
                      blockquote: ({ children }) => <blockquote className={styles.markdownQuote}>{children}</blockquote>,
                      code: ({ children }) => <code className={styles.markdownCode}>{children}</code>,
                      pre: ({ children }) => <pre className={styles.markdownPre}>{children}</pre>,
                      table: ({ children }) => (
                        <div className={styles.tableScroll}>
                          <table className={styles.markdownTable}>{children}</table>
                        </div>
                      ),
                      th: ({ children }) => <th className={`${styles.markdownCell} ${styles.markdownHeaderCell}`}>{children}</th>,
                      td: ({ children }) => <td className={styles.markdownCell}>{children}</td>,
                    }}
                  >
                    {message.content}
                  </ReactMarkdown>
                ) : (
                  message.content
                )}
              </div>
            </article>
          ))
        )}
        <div ref={endOfConversation} />
      </main>

      {status && (
        <div className={styles.status} role="status" aria-live="polite">
          {status}
          {isRunning && elapsedSeconds > 0 && (
            <span aria-hidden="true">
              {` · ${Math.floor(elapsedSeconds / 60)}:${String(elapsedSeconds % 60).padStart(2, "0")}`}
            </span>
          )}
        </div>
      )}
      {error && <p className={styles.error} role="alert">{error}</p>}

      <footer className={styles.composer}>
        <div className={styles.settings} aria-label="Model settings">
          {provider === "ollama" && <div className={styles.settingRow}>
            <label htmlFor="context-slider">Context length</label>
            <Slider
              id="context-slider"
              className={styles.slider}
              min={4096}
              max={65536}
              step={4096}
              value={contextLength}
              onChange={(_event, data) => setContextLength(data.value)}
              aria-label="Context length in tokens"
            />
            <span className={styles.settingValue}>{Math.round(contextLength / 1024)}k</span>
          </div>}
          <div className={styles.settingRow}>
            <label htmlFor="effort-slider">Reasoning effort</label>
            <Slider
              id="effort-slider"
              className={styles.slider}
              min={0}
              max={2}
              step={1}
              value={["low", "medium", "high"].indexOf(reasoningEffort)}
              onChange={(_event, data) => setReasoningEffort((["low", "medium", "high"] as const)[data.value])}
              aria-label="Reasoning effort"
            />
            <span className={styles.settingValue}>{reasoningEffort}</span>
          </div>
        </div>
        <div className={styles.composeBox}>
          <Textarea
            className={styles.input}
            aria-label={"Message the " + agentLabel}
            placeholder={"Message the " + agentLabel + "…"}
            value={draft}
            onChange={(_event, data) => setDraft(data.value)}
            onKeyDown={(event) => {
              if (event.key !== "Enter" || event.nativeEvent.isComposing) return;
              if (event.metaKey || event.ctrlKey) {
                event.preventDefault();
                const textarea = event.currentTarget;
                textarea.setRangeText("\n", textarea.selectionStart, textarea.selectionEnd, "end");
                setDraft(textarea.value);
              } else if (!event.shiftKey && !event.altKey) {
                event.preventDefault();
                if (!event.repeat) void handleSend();
              }
            }}
            resize="none"
            disabled={isRunning}
          />
          {isRunning ? (
            <Button
              className={styles.stopButton}
              appearance="secondary"
              aria-label="Stop generation"
              title="Stop generation"
              onClick={stopGeneration}
            >
              Stop
            </Button>
          ) : (
            <Button
              className={styles.sendButton}
              appearance="primary"
              aria-label="Send message"
              title="Send message"
              onClick={() => void handleSend()}
              disabled={!draft.trim()}
            >
              ↑
            </Button>
          )}
        </div>
        <span className={styles.composerHint}>
          Higher context uses more Ollama memory · High effort enables slower extended thinking · Enter to send · ⌘+Enter or Ctrl+Enter for a new line
        </span>
      </footer>

      {pendingAction && (
        <Dialog
          open
          onOpenChange={(_event, data) => {
            if (!data.open) resolveApproval(false);
          }}
        >
          <DialogSurface>
            <DialogBody>
              <DialogTitle>Approve this edit?</DialogTitle>
              <DialogContent>
                <Text>
                  “Allow all this session” automatically approves future edits until you turn it off or close this pane.
                </Text>
                <pre className={styles.approvalPreview}>{describeAction(pendingAction, host?.name)}</pre>
              </DialogContent>
              <DialogActions>
                <Button appearance="secondary" onClick={() => resolveApproval(false)}>
                  Decline
                </Button>
                <Button appearance="secondary" onClick={enableSessionApproval}>
                  Allow all this session
                </Button>
                <Button appearance="primary" onClick={() => resolveApproval(true)}>
                  Approve this edit
                </Button>
              </DialogActions>
            </DialogBody>
          </DialogSurface>
        </Dialog>
      )}
    </div>
  );
};

export default App;

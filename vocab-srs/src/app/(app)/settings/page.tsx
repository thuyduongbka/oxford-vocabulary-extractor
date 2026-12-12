"use client";

import { useSearchParams } from "next/navigation";
import { useEffect, useState, useSyncExternalStore } from "react";
import { api } from "@/lib/client";
import { WORD_INTERVALS, WORD_STYLES } from "@/lib/options";
import type { Provider, PublicAiKey, PublicSettings, WordStyle } from "@/lib/types";

interface Env {
  pushConfigured: boolean;
  vapidPublicKey: string;
  usingSupabase: boolean;
}
type Resp = { settings: PublicSettings; env: Env; email?: string };

const PROVIDERS: {
  id: Provider;
  name: string;
  keyUrl: string;
  keyHint: string;
  suggestions: string[];
  free?: boolean;
  note?: string;
}[] = [
  {
    id: "anthropic",
    name: "Claude",
    keyUrl: "https://console.anthropic.com/settings/keys",
    keyHint: "sk-ant-…",
    suggestions: ["claude-opus-5-5", "claude-sonnet-5-5", "claude-haiku-5-5"],
  },
  { id: "openai", name: "ChatGPT", keyUrl: "https://platform.openai.com/api-keys", keyHint: "sk-…", suggestions: [] },
  {
    id: "gemini",
    name: "Gemini",
    keyUrl: "https://aistudio.google.com/apikey",
    keyHint: "AIza… hoặc AQ.…",
    suggestions: ["gemini-3.5-flash", "gemini-flash-latest", "gemini-pro-latest"],
    free: true,
    note: "Gói free dùng được các model Flash, có giới hạn số lượt mỗi phút và mỗi ngày.",
  },
  {
    id: "openrouter",
    name: "OpenRouter",
    keyUrl: "https://openrouter.ai/settings/keys",
    keyHint: "sk-or-…",
    suggestions: ["openrouter/free", "google/gemma-4-31b-it:free"],
    free: true,
    note: "Model có đuôi :free là miễn phí (giới hạn lượt mỗi ngày). openrouter/free tự chọn một model free đang chạy được.",
  },
  {
    id: "groq",
    name: "Groq",
    keyUrl: "https://console.groq.com/keys",
    keyHint: "gsk_…",
    suggestions: ["openai/gpt-oss-120b", "llama-3.3-70b-versatile"],
    free: true,
    note: "Gói free, rất nhanh, giới hạn số lượt mỗi phút và mỗi ngày.",
  },
  {
    id: "cerebras",
    name: "Cerebras",
    keyUrl: "https://cloud.cerebras.ai/",
    keyHint: "csk-…",
    suggestions: ["gpt-oss-120b"],
    free: true,
    note: "Gói free, rất nhanh, giới hạn số lượt mỗi phút và mỗi ngày.",
  },
  {
    id: "mistral",
    name: "Mistral",
    keyUrl: "https://console.mistral.ai/api-keys",
    keyHint: "key Mistral",
    suggestions: ["mistral-small-latest", "mistral-medium-latest", "mistral-large-latest"],
    free: true,
    note: "Gói Experiment miễn phí (cần xác minh số điện thoại), giới hạn lượt.",
  },
];

export default function SettingsPage() {
  const [data, setData] = useState<Resp | null>(null);
  const [error, setError] = useState("");
  const welcome = useSearchParams().get("welcome") === "1";

  useEffect(() => {
    api<Resp>("/api/settings").then(setData).catch((e) => setError(e.message));
  }, []);

  // POST responses don't repeat the account email, so keep the one we already have
  const onSaved = (r: Resp) => setData((prev) => ({ ...r, email: r.email ?? prev?.email }));

  if (error && !data) return <p className="rounded-xl bg-red-50 px-4 py-3 text-red-700">{error}</p>;
  if (!data) return <div className="card h-64 animate-pulse" />;

  return (
    <div className="space-y-5">
      <h1 className="text-lg font-bold">Cài đặt</h1>
      {welcome && (
        <p className="rounded-xl bg-emerald-50 px-4 py-3 text-emerald-800">
          Chào mừng bạn! Bước đầu tiên: chọn AI và dán API key của riêng bạn bên dưới. Gemini có gói miễn phí:
          bấm “Lấy API key ở đâu?” để tạo.
        </p>
      )}
      <AISettings data={data} onSaved={onSaved} />
      <NotificationSettings data={data} onSaved={onSaved} />
      <WordPushSettings data={data} onSaved={onSaved} />
      <StudySettings data={data} onSaved={onSaved} />
      <section className="card space-y-2 text-sm text-slate-600">
        <p>
          Lưu dữ liệu:{" "}
          <b>{data.env.usingSupabase ? "Supabase (đồng bộ mọi thiết bị)" : "file cục bộ .data/db-v2.json (chế độ thử trên máy)"}</b>
        </p>
        {data.email && (
          <p>
            Tài khoản: <b>{data.email}</b>
          </p>
        )}
        <button
            className="font-medium text-red-600"
            onClick={async () => {
              await api("/api/login", { method: "DELETE" });
              // Full reload so no cached page data survives the logout.
              // eslint-disable-next-line @next/next/no-location-assign-relative-destination
              location.href = "/login";
            }}
          >
            Đăng xuất
          </button>
      </section>
    </div>
  );
}

type KeyDraft = { provider: Provider; key: string; model: string };

function AISettings({ data, onSaved }: { data: Resp; onSaved: (r: Resp) => void }) {
  const keys = data.settings.aiKeys;
  const env = data.settings.envProviders;
  /** "new" = adding a key, an id = editing that key, null = form closed */
  const [editing, setEditing] = useState<string | null>(keys.length === 0 ? "new" : null);
  const [confirmRemove, setConfirmRemove] = useState("");
  const [busy, setBusy] = useState(false);
  const [msg, setMsg] = useState<{ ok: boolean; text: string } | null>(null);

  const asPatch = (k: PublicAiKey) => ({ id: k.id, provider: k.provider, model: k.model });

  async function saveList(list: { id?: string; provider: Provider; model: string; key?: string }[], okText: string) {
    setBusy(true);
    setMsg(null);
    try {
      onSaved(await api<Resp>("/api/settings", { body: { aiKeys: list } }));
      setMsg({ ok: true, text: okText });
      return true;
    } catch (e) {
      setMsg({ ok: false, text: (e as Error).message });
      return false;
    } finally {
      setBusy(false);
    }
  }

  function move(i: number, dir: -1 | 1) {
    const list = keys.map(asPatch);
    [list[i], list[i + dir]] = [list[i + dir], list[i]];
    saveList(list, "Đã đổi thứ tự.");
  }

  async function submit(d: KeyDraft) {
    const list = keys.map(asPatch) as { id?: string; provider: Provider; model: string; key?: string }[];
    const entry = { provider: d.provider, model: d.model, key: d.key.trim() || undefined };
    if (editing === "new") list.push(entry);
    else list.splice(keys.findIndex((k) => k.id === editing), 1, { ...entry, id: editing! });
    if (await saveList(list, editing === "new" ? "Đã thêm key." : "Đã lưu.")) setEditing(null);
  }

  const editingKey = keys.find((k) => k.id === editing);

  return (
    <section className="card space-y-4">
      <div>
        <h2 className="font-semibold">AI phân tích từ</h2>
        <p className="text-sm text-slate-500">
          Thêm một hoặc nhiều API key, cùng loại cũng được. App dùng key số 1 trước; nếu key đó lỗi (sai key, hết
          quota, quá tải…) thì tự chuyển sang key tiếp theo.
        </p>
      </div>

      {keys.length > 0 && (
        <ol className="divide-y divide-slate-100 overflow-hidden rounded-xl ring-1 ring-slate-200">
          {keys.map((k, i) => {
            const meta = PROVIDERS.find((p) => p.id === k.provider)!;
            return (
              <li key={k.id} className="flex items-center gap-3 px-3 py-2.5">
                <span className="flex h-6 w-6 shrink-0 items-center justify-center rounded-full bg-indigo-50 text-xs font-bold text-indigo-700">
                  {i + 1}
                </span>
                <div className="min-w-0 flex-1">
                  <p className="text-sm font-semibold">
                    {meta.name} <span className="font-mono text-xs font-normal text-slate-400">{k.hint}</span>
                  </p>
                  <p className="truncate font-mono text-xs text-slate-500">{k.model || "chưa chọn model"}</p>
                </div>
                {confirmRemove === k.id ? (
                  <div className="flex shrink-0 items-center gap-1 text-sm">
                    <button className="rounded-lg px-2 py-1 text-slate-500" onClick={() => setConfirmRemove("")}>
                      Huỷ
                    </button>
                    <button
                      className="rounded-lg bg-red-600 px-2 py-1 font-medium text-white"
                      disabled={busy}
                      onClick={async () => {
                        setConfirmRemove("");
                        await saveList(keys.filter((x) => x.id !== k.id).map(asPatch), "Đã xoá key.");
                        if (editing === k.id) setEditing(null);
                      }}
                    >
                      Xoá
                    </button>
                  </div>
                ) : (
                  <div className="flex shrink-0 items-center text-slate-400">
                    <button className="rounded-lg px-1.5 py-1 hover:bg-slate-100 hover:text-slate-700 disabled:opacity-30" disabled={busy || i === 0} onClick={() => move(i, -1)} aria-label="Ưu tiên hơn">
                      ↑
                    </button>
                    <button className="rounded-lg px-1.5 py-1 hover:bg-slate-100 hover:text-slate-700 disabled:opacity-30" disabled={busy || i === keys.length - 1} onClick={() => move(i, 1)} aria-label="Ưu tiên kém hơn">
                      ↓
                    </button>
                    <button className="rounded-lg px-1.5 py-1 text-sm font-medium text-indigo-600 hover:bg-slate-100" onClick={() => { setEditing(k.id); setMsg(null); }}>
                      Sửa
                    </button>
                    <button className="rounded-lg px-1.5 py-1 hover:bg-slate-100 hover:text-red-600" onClick={() => setConfirmRemove(k.id)} aria-label="Xoá key">
                      ✕
                    </button>
                  </div>
                )}
              </li>
            );
          })}
        </ol>
      )}
      {keys.length === 0 && env.length > 0 && (
        <p className="text-sm text-slate-500">Đang dùng key từ biến môi trường ({env.join(", ")}) vì chưa lưu key nào.</p>
      )}

      {editing ? (
        <KeyForm
          key={editing}
          initial={editingKey}
          busy={busy}
          canCancel={keys.length > 0}
          onCancel={() => {
            setEditing(null);
            setMsg(null);
          }}
          onSubmit={submit}
          onMessage={setMsg}
        />
      ) : (
        <button
          className="btn-ghost w-full border-dashed text-sm"
          onClick={() => {
            setEditing("new");
            setMsg(null);
          }}
          disabled={keys.length >= 10}
        >
          + Thêm key
        </button>
      )}
      {msg && <p className={`whitespace-pre-line text-sm ${msg.ok ? "text-emerald-700" : "text-red-600"}`}>{msg.text}</p>}
    </section>
  );
}

function KeyForm({
  initial,
  busy,
  canCancel,
  onCancel,
  onSubmit,
  onMessage,
}: {
  initial?: PublicAiKey;
  busy: boolean;
  canCancel: boolean;
  onCancel: () => void;
  onSubmit: (d: KeyDraft) => void;
  onMessage: (m: { ok: boolean; text: string } | null) => void;
}) {
  const [provider, setProvider] = useState<Provider>(initial?.provider ?? "gemini");
  const [key, setKey] = useState("");
  const [model, setModel] = useState(initial?.model ?? PROVIDERS.find((p) => p.id === "gemini")!.suggestions[0]);
  const [available, setAvailable] = useState<string[]>([]);
  const [checking, setChecking] = useState(false);
  const meta = PROVIDERS.find((p) => p.id === provider)!;
  // a saved key is kept unless a new one is typed; switching provider needs a new key
  const keepsSaved = Boolean(initial && initial.provider === provider);

  function pickProvider(p: Provider) {
    setProvider(p);
    setAvailable([]);
    onMessage(null);
    setModel(initial?.provider === p ? initial.model : (PROVIDERS.find((x) => x.id === p)!.suggestions[0] ?? ""));
  }

  async function check() {
    setChecking(true);
    onMessage(null);
    try {
      const r = await api<{ models: string[] }>("/api/models", {
        body: { provider, apiKey: key.trim() || undefined, keyId: keepsSaved ? initial!.id : undefined },
      });
      setAvailable(r.models);
      if (!model && r.models[0]) setModel(r.models[0]);
      onMessage({ ok: true, text: `Key hợp lệ. Tìm thấy ${r.models.length} model.` });
    } catch (e) {
      onMessage({ ok: false, text: (e as Error).message });
    } finally {
      setChecking(false);
    }
  }

  const options = [...new Set([...available, ...meta.suggestions])];
  const canSave = !busy && (key.trim() !== "" || keepsSaved) && model.trim() !== "";

  return (
    <form
      className="space-y-3 rounded-xl bg-slate-50 p-3 ring-1 ring-slate-200"
      onSubmit={(e) => {
        e.preventDefault();
        if (canSave) onSubmit({ provider, key, model });
      }}
    >
      <p className="text-sm font-semibold">{initial ? "Sửa key" : "Thêm key"}</p>
      <div className="flex flex-wrap gap-2">
        {PROVIDERS.map((p) => (
          <button
            key={p.id}
            type="button"
            onClick={() => pickProvider(p.id)}
            className={`flex items-center gap-1.5 rounded-xl px-3 py-2 text-sm font-semibold ring-1 ${
              provider === p.id ? "bg-indigo-600 text-white ring-indigo-600" : "bg-white text-slate-700 ring-slate-200"
            }`}
          >
            {p.name}
            {p.free && (
              <span
                className={`rounded-full px-1.5 text-[10px] font-bold uppercase ${
                  provider === p.id ? "bg-white/20 text-white" : "bg-emerald-100 text-emerald-700"
                }`}
              >
                free
              </span>
            )}
          </button>
        ))}
      </div>
      {meta.note && <p className="text-xs text-slate-500">{meta.note}</p>}
      <div className="space-y-1.5">
        <input
          type="password"
          className="input font-mono text-sm"
          placeholder={keepsSaved ? `Đã lưu (${initial!.hint}). Dán key mới để thay.` : `API key ${meta.name}: ${meta.keyHint}`}
          value={key}
          onChange={(e) => setKey(e.target.value)}
          autoComplete="off"
          aria-label={`API key ${meta.name}`}
        />
        <a href={meta.keyUrl} target="_blank" rel="noreferrer" className="text-xs font-medium text-indigo-600">
          Lấy API key {meta.name} ở đâu? ↗
        </a>
      </div>
      <div className="space-y-1.5">
        <div className="flex gap-2">
          <input
            list={`models-${provider}`}
            className="input font-mono text-sm"
            placeholder="Model, bấm “Kiểm tra key” để xem danh sách"
            value={model}
            onChange={(e) => setModel(e.target.value)}
            aria-label="Model"
          />
          <datalist id={`models-${provider}`}>
            {options.map((m) => (
              <option key={m} value={m} />
            ))}
          </datalist>
          <button type="button" className="btn-ghost shrink-0 text-sm" onClick={check} disabled={checking || (!key.trim() && !keepsSaved)}>
            {checking ? "…" : "Kiểm tra key"}
          </button>
        </div>
        {provider === "anthropic" && (
          <p className="text-xs text-slate-500">
            claude-opus-5-5 cho chất lượng tốt nhất. claude-haiku-5-5 nhanh và rẻ hơn nhiều, cũng đủ tốt để giải thích từ vựng.
          </p>
        )}
      </div>
      <div className="flex gap-2">
        <button className="btn-primary flex-1" disabled={!canSave}>
          {busy ? "Đang lưu…" : initial ? "Lưu" : "Thêm key"}
        </button>
        {canCancel && (
          <button type="button" className="btn-ghost" onClick={onCancel}>
            Huỷ
          </button>
        )}
      </div>
    </form>
  );
}

const noopSubscribe = () => () => {};

function detectPushSupport(): "ok" | "ios-install" | "no" {
  if ("serviceWorker" in navigator && "PushManager" in window) return "ok";
  const ios = /iPad|iPhone|iPod/.test(navigator.userAgent);
  const standalone = window.matchMedia("(display-mode: standalone)").matches;
  return ios && !standalone ? "ios-install" : "no";
}

/** The service worker registration, registering it first if needed; fails instead of waiting forever. */
async function getRegistration(): Promise<ServiceWorkerRegistration> {
  if (!(await navigator.serviceWorker.getRegistration("/"))) {
    await navigator.serviceWorker.register("/sw.js", { scope: "/", updateViaCache: "none" });
  }
  return Promise.race([
    navigator.serviceWorker.ready,
    new Promise<never>((_, reject) =>
      setTimeout(() => reject(new Error("Service worker chưa sẵn sàng. Tải lại trang rồi thử lại.")), 10_000),
    ),
  ]);
}

function sameKey(s: PushSubscription, key: Uint8Array) {
  const k = s.options.applicationServerKey;
  if (!k) return true;
  const a = new Uint8Array(k);
  return a.length === key.length && a.every((v, i) => v === key[i]);
}

/** "00:00", "00:15", … "23:45" */
const TIME_OPTIONS = Array.from({ length: 96 }, (_, i) => {
  const m = i * 15;
  return `${String(Math.floor(m / 60)).padStart(2, "0")}:${String(m % 60).padStart(2, "0")}`;
});

function urlBase64ToUint8Array(base64: string) {
  const padding = "=".repeat((4 - (base64.length % 4)) % 4);
  const raw = atob((base64 + padding).replace(/-/g, "+").replace(/_/g, "/"));
  return Uint8Array.from(raw, (c) => c.charCodeAt(0));
}

function NotificationSettings({ data, onSaved }: { data: Resp; onSaved: (r: Resp) => void }) {
  const support = useSyncExternalStore(noopSubscribe, detectPushSupport, () => "checking" as const);
  const [sub, setSub] = useState<PushSubscription | null>(null);
  const [times, setTimes] = useState<string[]>(data.settings.notifyTimes);
  const [msg, setMsg] = useState<{ ok: boolean; text: string } | null>(null);
  const [busy, setBusy] = useState(false);

  useEffect(() => {
    if (support !== "ok") return;
    getRegistration()
      .then((reg) => reg.pushManager.getSubscription())
      .then((s) => {
        setSub(s);
        // The browser may still hold a subscription the server no longer knows (other account,
        // database reset): send it again so "Đang bật" really means the server can reach us.
        if (s && Notification.permission === "granted") {
          api("/api/push", { body: { subscription: s.toJSON() } }).catch(() => {});
        }
      })
      .catch(() => {});
  }, [support]);

  async function enable() {
    setBusy(true);
    setMsg(null);
    try {
      const perm = await Notification.requestPermission();
      if (perm !== "granted") {
        throw new Error(
          "Thông báo đang bị chặn. Trên Android: giữ biểu tượng app → Thông tin ứng dụng → Thông báo → bật, rồi thử lại.",
        );
      }
      const reg = await getRegistration();
      const key = urlBase64ToUint8Array(data.env.vapidPublicKey);
      let s = await reg.pushManager.getSubscription();
      if (s && !sameKey(s, key)) {
        // made with an older server key: the push service would reject every message
        await s.unsubscribe();
        s = null;
      }
      s ??= await reg.pushManager.subscribe({ userVisibleOnly: true, applicationServerKey: key });
      await api("/api/push", { body: { subscription: s.toJSON() } });
      setSub(s);
      setMsg({ ok: true, text: "Đã bật thông báo cho thiết bị này." });
    } catch (e) {
      setMsg({ ok: false, text: (e as Error).message });
    } finally {
      setBusy(false);
    }
  }

  async function disable() {
    if (!sub) return;
    setBusy(true);
    try {
      await api("/api/push", { method: "DELETE", body: { endpoint: sub.endpoint } });
      await sub.unsubscribe();
      setSub(null);
      setMsg({ ok: true, text: "Đã tắt thông báo trên thiết bị này." });
    } catch (e) {
      setMsg({ ok: false, text: (e as Error).message });
    } finally {
      setBusy(false);
    }
  }

  async function test() {
    setBusy(true);
    setMsg(null);
    try {
      const r = await api<{ sent: number; errors: string[] }>("/api/push", { method: "PUT" });
      if (r.sent > 0) {
        setMsg({
          ok: true,
          text: `Đã gửi tới ${r.sent} thiết bị. Nếu sau vài giây không thấy gì: kiểm tra Thông báo của app trong cài đặt Android, và tắt chế độ Không làm phiền.`,
        });
      } else if (r.errors.length > 0) {
        setMsg({ ok: false, text: `Gửi thất bại (${r.errors[0]}). Bấm Tắt rồi Bật lại thông báo.` });
      } else {
        setMsg({ ok: false, text: "Server chưa có thiết bị nào của bạn. Bấm Tắt rồi Bật lại thông báo." });
      }
    } catch (e) {
      setMsg({ ok: false, text: (e as Error).message });
    } finally {
      setBusy(false);
    }
  }

  async function saveTimes(next: string[]) {
    const sorted = [...new Set(next)].sort();
    setTimes(sorted);
    try {
      onSaved(await api<Resp>("/api/settings", { body: { notifyTimes: sorted } }));
    } catch (e) {
      setMsg({ ok: false, text: (e as Error).message });
    }
  }

  return (
    <section className="card space-y-4">
      <div>
        <h2 className="font-semibold">Thông báo nhắc ôn</h2>
        <p className="text-sm text-slate-500">Mỗi thiết bị (điện thoại, máy tính) cần bật riêng.</p>
      </div>

      {!data.env.pushConfigured && (
        <p className="rounded-xl bg-amber-50 px-3 py-2 text-sm text-amber-800">
          Server chưa có VAPID key nên chưa gửi được thông báo. Xem hướng dẫn trong README.
        </p>
      )}
      {support === "ios-install" && (
        <p className="rounded-xl bg-sky-50 px-3 py-2 text-sm text-sky-900">
          Trên iPhone: bấm nút <b>Chia sẻ</b> rồi chọn <b>Thêm vào MH chính</b>. Sau đó mở app từ màn hình chính và vào lại trang này để bật thông báo (cần iOS 16.4 trở lên).
        </p>
      )}
      {support === "no" && <p className="text-sm text-slate-500">Trình duyệt này không hỗ trợ thông báo đẩy.</p>}

      {support === "ok" && data.env.pushConfigured && (
        <div className="flex flex-wrap gap-2">
          {sub ? (
            <>
              <span className="btn bg-emerald-50 text-emerald-700">🔔 Đang bật</span>
              <button className="btn-ghost" onClick={test} disabled={busy}>
                Gửi thử
              </button>
              <button className="btn-ghost text-red-600" onClick={disable} disabled={busy}>
                Tắt
              </button>
            </>
          ) : (
            <button className="btn-primary" onClick={enable} disabled={busy}>
              🔔 Bật thông báo trên thiết bị này
            </button>
          )}
        </div>
      )}

      <div className="space-y-2">
        <p className="text-sm font-medium">Giờ nhắc ({data.settings.timezone})</p>
        <div className="flex flex-wrap items-center gap-2">
          {times.map((t) => (
            <span
              key={t}
              className="inline-flex items-center gap-1 rounded-full bg-indigo-600 py-1 pl-3 pr-1 text-sm font-medium text-white"
            >
              {t}
              <button
                onClick={() => saveTimes(times.filter((x) => x !== t))}
                className="flex h-6 w-6 items-center justify-center rounded-full hover:bg-indigo-500"
                aria-label={`Bỏ giờ ${t}`}
              >
                ✕
              </button>
            </span>
          ))}
          {times.length === 0 && <span className="text-sm text-slate-500">Chưa có giờ nhắc nào.</span>}
          <select
            className="select h-8"
            value=""
            onChange={(e) => e.target.value && saveTimes([...times, e.target.value])}
            aria-label="Thêm giờ nhắc"
          >
            <option value="">+ Thêm giờ</option>
            {TIME_OPTIONS.filter((t) => !times.includes(t)).map((t) => (
              <option key={t} value={t}>
                {t}
              </option>
            ))}
          </select>
        </div>
        <p className="text-xs text-slate-500">
          Chỉ nhắc khi có thẻ cần ôn. Giờ chọn được theo bước 15 phút; để nhắc đúng giờ cần một job trên cron-job.org gọi
          server mỗi 15 phút (xem README). Không có job đó thì chỉ có 1 lần nhắc lúc 8h sáng.
        </p>
      </div>

      {msg && <p className={`text-sm ${msg.ok ? "text-emerald-700" : "text-red-600"}`}>{msg.text}</p>}
    </section>
  );
}

const INTERVAL_LABEL: Record<number, string> = { 0: "Tắt" };

/** Silent notifications that show one notebook word every few hours, like a lock-screen widget. */
function WordPushSettings({ data, onSaved }: { data: Resp; onSaved: (r: Resp) => void }) {
  const s = data.settings;
  const [msg, setMsg] = useState<{ ok: boolean; text: string } | null>(null);
  const [busy, setBusy] = useState(false);

  async function save(patch: Partial<Pick<PublicSettings, "wordEveryHours" | "wordFrom" | "wordTo" | "wordStyles">>) {
    setMsg(null);
    try {
      onSaved(await api<Resp>("/api/settings", { body: patch }));
    } catch (e) {
      setMsg({ ok: false, text: (e as Error).message });
    }
  }

  async function test(style: WordStyle) {
    setBusy(true);
    setMsg(null);
    try {
      const r = await api<{ sent: number; errors: string[] }>("/api/push", {
        method: "PUT",
        body: { kind: "word", style },
      });
      setMsg(
        r.sent > 0
          ? {
              ok: true,
              text:
                style === "info"
                  ? "Đã gửi. Thẻ này im lặng, kéo thanh thông báo xuống để xem."
                  : "Đã gửi. Không thấy nút? Kéo thông báo xuống (hoặc bấm mũi tên ⌄ trên thông báo) để mở rộng.",
            }
          : { ok: false, text: r.errors[0] ? `Gửi thất bại (${r.errors[0]})` : "Hãy bật thông báo ở mục trên trước." },
      );
    } catch (e) {
      setMsg({ ok: false, text: (e as Error).message });
    } finally {
      setBusy(false);
    }
  }

  const select = "select";
  return (
    <section className="card space-y-3">
      <div>
        <h2 className="font-semibold">Từ vựng định kỳ</h2>
        <p className="text-sm text-slate-500">
          Cứ vài giờ hiện 1 thẻ trên thanh thông báo; thẻ mới thay chỗ thẻ cũ. Ưu tiên thẻ đang đến hạn ôn: bấm “Xem đáp
          án” rồi “Nhớ ✓ / Quên ✗” là được tính như ôn trong app. Thẻ “Từ” im lặng; thẻ có nút báo như thông báo thường để
          Android không thu gọn mất nút.
        </p>
      </div>
      <div className="flex flex-wrap items-center gap-2 text-sm">
        <span>Mỗi</span>
        <select
          className={select}
          value={s.wordEveryHours}
          onChange={(e) => save({ wordEveryHours: Number(e.target.value) })}
          aria-label="Bao lâu gửi một từ"
        >
          {WORD_INTERVALS.map((h) => (
            <option key={h} value={h}>
              {INTERVAL_LABEL[h] ?? `${h} giờ`}
            </option>
          ))}
        </select>
        {s.wordEveryHours > 0 && (
          <>
            <span>từ</span>
            <select className={select} value={s.wordFrom} onChange={(e) => save({ wordFrom: e.target.value })} aria-label="Bắt đầu">
              {TIME_OPTIONS.map((t) => (
                <option key={t} value={t}>
                  {t}
                </option>
              ))}
            </select>
            <span>đến</span>
            <select className={select} value={s.wordTo} onChange={(e) => save({ wordTo: e.target.value })} aria-label="Kết thúc">
              {TIME_OPTIONS.map((t) => (
                <option key={t} value={t}>
                  {t}
                </option>
              ))}
            </select>
          </>
        )}
      </div>
      {s.wordEveryHours > 0 && (
        <div className="flex flex-wrap gap-1.5">
          {WORD_STYLES.map((st) => {
            const on = s.wordStyles.includes(st.id);
            const next: WordStyle[] = on ? s.wordStyles.filter((x) => x !== st.id) : [...s.wordStyles, st.id];
            return (
              <button
                key={st.id}
                disabled={on && s.wordStyles.length === 1}
                onClick={() => save({ wordStyles: next })}
                className={`rounded-full px-3 py-1.5 text-sm font-medium ring-1 ${
                  on ? "bg-indigo-600 text-white ring-indigo-600" : "bg-white text-slate-600 ring-slate-200"
                }`}
              >
                {on ? "✓ " : ""}
                {st.label}
              </button>
            );
          })}
        </div>
      )}
      <div className="flex flex-wrap items-center gap-1.5 text-sm">
        <span className="text-slate-500">Gửi thử:</span>
        {WORD_STYLES.map((st) => (
          <button key={st.id} className="btn-ghost px-3 py-1.5 text-sm" onClick={() => test(st.id)} disabled={busy}>
            {st.id === "info" ? "Từ" : st.id === "quiz" ? "Đố" : "Tự viết"}
          </button>
        ))}
      </div>
      {msg && <p className={`text-sm ${msg.ok ? "text-emerald-700" : "text-red-600"}`}>{msg.text}</p>}
    </section>
  );
}

function StudySettings({ data, onSaved }: { data: Resp; onSaved: (r: Resp) => void }) {
  const [n, setN] = useState(data.settings.newPerDay);
  const [saved, setSaved] = useState(false);
  return (
    <section className="card space-y-3">
      <h2 className="font-semibold">Học tập</h2>
      <label className="flex items-center justify-between gap-3">
        <span className="text-sm">Số thẻ mới tối đa mỗi ngày</span>
        <input
          type="number"
          min={0}
          max={200}
          className="input w-24 text-center"
          value={n}
          onChange={(e) => {
            setN(Number(e.target.value));
            setSaved(false);
          }}
          onBlur={async () => {
            onSaved(await api<Resp>("/api/settings", { body: { newPerDay: n } }));
            setSaved(true);
          }}
        />
      </label>
      <p className="text-xs text-slate-500">
        Mỗi cụm từ tạo ra 3 thẻ: nhớ nghĩa (ngay), điền chỗ trống (sau 1 ngày), dịch sang Anh (sau 3 ngày).
        {saved && <span className="text-emerald-700"> Đã lưu.</span>}
      </p>
    </section>
  );
}

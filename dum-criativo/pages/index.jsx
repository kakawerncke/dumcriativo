import { useState, useEffect } from "react";

// ─── Constants ────────────────────────────────────────────────────────────────

const STORAGE_KEY = "dum-dnas-v2";

const VOICE_OPTIONS = [
  "Próximo e humano", "Profissional", "Descontraído", "Técnico",
  "Emotivo", "Direto ao ponto", "Inspirador", "Informativo",
  "Divertido", "Acolhedor", "Sério", "Irreverente",
];

// ─── Storage ──────────────────────────────────────────────────────────────────

function loadDNAs() {
  if (typeof window === "undefined") return [];
  try { return JSON.parse(localStorage.getItem(STORAGE_KEY) || "[]"); }
  catch { return []; }
}

function saveDNAs(list) {
  if (typeof window === "undefined") return;
  localStorage.setItem(STORAGE_KEY, JSON.stringify(list));
}

function uid() {
  return Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
}

function emptyDNA() {
  return {
    id: uid(), name: "", segment: "", description: "", targetAudience: "",
    voiceTags: [], voiceDescription: "", canSay: [], cannotSay: [],
    services: [], examples: [],
    createdAt: new Date().toISOString(), updatedAt: new Date().toISOString(),
  };
}

// ─── Word Document Generator ──────────────────────────────────────────────────

async function downloadWord(dna, content) {
  const {
    Document, Packer, Paragraph, TextRun, AlignmentType, BorderStyle,
  } = await import("docx");

  const date = new Date().toLocaleDateString("pt-BR", {
    day: "2-digit", month: "long", year: "numeric",
  });

  const sp = (b = 0, a = 0) => ({ spacing: { before: b, after: a } });

  const rule = (color = "111111", size = 6) =>
    new Paragraph({
      text: "",
      border: { bottom: { style: BorderStyle.SINGLE, size, color } },
      ...sp(80, 80),
    });

  const thinRule = () =>
    new Paragraph({
      text: "",
      border: { bottom: { style: BorderStyle.SINGLE, size: 2, color: "DDDDDD" } },
      ...sp(40, 40),
    });

  const gap = (n = 1) =>
    Array.from({ length: n }, () => new Paragraph({ text: "", ...sp(0, 0) }));

  const fieldLabel = (txt) =>
    new Paragraph({
      children: [new TextRun({
        text: txt.toUpperCase(), bold: true, size: 16,
        color: "999999", font: "Arial",
      })],
      ...sp(200, 60),
    });

  const bodyText = (txt) =>
    new Paragraph({
      children: [new TextRun({ text: txt, size: 22, font: "Arial", color: "333333" })],
      ...sp(0, 80),
    });

  const highlightText = (txt) =>
    new Paragraph({
      children: [new TextRun({
        text: `"${txt}"`, size: 28, font: "Arial",
        bold: true, color: "111111",
      })],
      shading: { fill: "F5F5F5" },
      ...sp(40, 40),
    });

  const sectionTitle = (txt) =>
    new Paragraph({
      children: [new TextRun({
        text: txt, bold: true, size: 32,
        font: "Arial", color: "000000", allCaps: true,
      })],
      ...sp(400, 80),
    });

  const contentHeader = (txt, bg = "111111") =>
    new Paragraph({
      children: [new TextRun({
        text: txt, bold: true, size: 22,
        font: "Arial", color: "FFFFFF",
      })],
      shading: { fill: bg },
      ...sp(160, 80),
    });

  const children = [
    // ── Agency Header ──────────────────────────────────────────────────────────
    new Paragraph({
      children: [new TextRun({
        text: "D.UM CRIATIVO", bold: true, size: 56, font: "Arial", color: "000000",
      })],
      ...sp(0, 80),
    }),
    new Paragraph({
      children: [new TextRun({
        text: `Pauta de Conteúdo — ${dna.name}`,
        size: 28, font: "Arial", color: "444444",
      })],
      ...sp(0, 60),
    }),
    new Paragraph({
      children: [new TextRun({
        text: `Gerado em ${date}`, size: 20, font: "Arial", color: "AAAAAA",
      })],
      ...sp(0, 160),
    }),
    rule("000000", 10),
    ...gap(1),

    // ── Posts ──────────────────────────────────────────────────────────────────
    ...(content.posts.length > 0 ? [
      sectionTitle(`Posts para Feed — ${content.posts.length} ${content.posts.length === 1 ? "post" : "posts"}`),
      thinRule(),
    ] : []),

    ...content.posts.flatMap((post, i) => [
      ...gap(1),
      contentHeader(`  POST ${String(i + 1).padStart(2, "0")}`, "111111"),

      fieldLabel("Copy da Imagem"),
      highlightText(post.imageCopy),

      fieldLabel("Legenda / Caption"),
      bodyText(post.caption),

      fieldLabel("Call to Action"),
      new Paragraph({
        children: [new TextRun({
          text: post.cta, size: 22, font: "Arial",
          bold: true, color: "111111",
        })],
        ...sp(0, 80),
      }),

      thinRule(),
    ]),

    // ── Reels ──────────────────────────────────────────────────────────────────
    ...(content.reels.length > 0 ? [
      ...gap(2),
      sectionTitle(`Reels — ${content.reels.length} ${content.reels.length === 1 ? "reel" : "reels"}`),
      thinRule(),
    ] : []),

    ...content.reels.flatMap((reel, i) => [
      ...gap(1),
      contentHeader(`  REEL ${String(i + 1).padStart(2, "0")}`, "333333"),

      fieldLabel("Hook — Primeiros 3 Segundos"),
      highlightText(reel.hook),

      fieldLabel("Roteiro Completo"),
      bodyText(reel.script),

      fieldLabel("Legenda / Caption"),
      bodyText(reel.caption),

      thinRule(),
    ]),

    // ── Footer ─────────────────────────────────────────────────────────────────
    ...gap(2),
    rule("000000", 4),
    new Paragraph({
      children: [new TextRun({
        text: "D.UM CRIATIVO — Conteúdo gerado com inteligência artificial e revisão criativa.",
        size: 16, font: "Arial", color: "BBBBBB", italics: true,
      })],
      alignment: AlignmentType.CENTER,
      ...sp(100, 0),
    }),
  ];

  const doc = new Document({
    creator: "D.UM Criativo",
    title: `Pauta — ${dna.name}`,
    sections: [{
      properties: {
        page: { margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } },
      },
      children,
    }],
  });

  const blob = await Packer.toBlob(doc);
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  const dateStr = new Date().toISOString().slice(0, 10);
  a.href = url;
  a.download = `${dna.name.replace(/\s+/g, "_")}_pauta_${dateStr}.docx`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 5_000);
}

// ─── UI Components ────────────────────────────────────────────────────────────

const css = `
  * { box-sizing: border-box; }
  body { margin: 0; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Helvetica, sans-serif; background: #F5F5F5; color: #111; }
  input, textarea, button, select { font-family: inherit; }
  input:focus, textarea:focus { border-color: #111 !important; outline: none; }
  textarea { resize: vertical; }
  ::-webkit-scrollbar { width: 6px; }
  ::-webkit-scrollbar-track { background: #F0F0F0; }
  ::-webkit-scrollbar-thumb { background: #CCC; border-radius: 3px; }
  @keyframes spin { to { transform: rotate(360deg); } }
`;

function Btn({ children, onClick, variant = "primary", disabled, small, full }) {
  const vs = {
    primary: { background: "#111", color: "#FFF", border: "none" },
    outline:  { background: "#FFF", color: "#111", border: "1px solid #CCC" },
    ghost:    { background: "transparent", color: "#777", border: "1px solid #E5E5E5" },
    danger:   { background: "#FFF", color: "#B91C1C", border: "1px solid #FCA5A5" },
  };
  return (
    <button
      onClick={disabled ? undefined : onClick}
      style={{
        ...(vs[variant] || vs.primary),
        padding: small ? "7px 14px" : "10px 22px",
        borderRadius: 6,
        fontSize: small ? 12 : 14,
        fontWeight: 600,
        cursor: disabled ? "not-allowed" : "pointer",
        opacity: disabled ? 0.4 : 1,
        letterSpacing: "-0.01em",
        lineHeight: 1.3,
        whiteSpace: "nowrap",
        flexShrink: 0,
        width: full ? "100%" : undefined,
        transition: "opacity 0.1s",
      }}
    >
      {children}
    </button>
  );
}

function Lbl({ children }) {
  return (
    <div style={{
      fontSize: 11, fontWeight: 700, color: "#888",
      textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: 6,
    }}>
      {children}
    </div>
  );
}

function Inp({ label, value, onChange, placeholder, required }) {
  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 0 }}>
      {label && <Lbl>{label}{required && " *"}</Lbl>}
      <input
        value={value}
        onChange={e => onChange(e.target.value)}
        placeholder={placeholder}
        style={{
          padding: "10px 12px", border: "1px solid #E0E0E0",
          borderRadius: 6, fontSize: 14, color: "#111",
          background: "#FFF", width: "100%",
        }}
      />
    </div>
  );
}

function Txt({ label, value, onChange, placeholder, rows = 3, required }) {
  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 0 }}>
      {label && <Lbl>{label}{required && " *"}</Lbl>}
      <textarea
        value={value}
        onChange={e => onChange(e.target.value)}
        placeholder={placeholder}
        rows={rows}
        style={{
          padding: "10px 12px", border: "1px solid #E0E0E0",
          borderRadius: 6, fontSize: 14, color: "#111",
          background: "#FFF", lineHeight: 1.6, width: "100%",
        }}
      />
    </div>
  );
}

function Sec({ label, desc, children }) {
  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
      <div style={{ borderBottom: "2px solid #111", paddingBottom: 8 }}>
        <div style={{ fontWeight: 800, fontSize: 12, textTransform: "uppercase", letterSpacing: "0.1em", color: "#111" }}>
          {label}
        </div>
        {desc && <div style={{ fontSize: 12, color: "#888", marginTop: 3 }}>{desc}</div>}
      </div>
      {children}
    </div>
  );
}

function ListInput({ values, onChange, placeholder, hint }) {
  const [v, setV] = useState("");
  const add = () => {
    const t = v.trim();
    if (t && !values.includes(t)) onChange([...values, t]);
    setV("");
  };
  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
      <div style={{ display: "flex", gap: 8 }}>
        <input
          value={v}
          onChange={e => setV(e.target.value)}
          onKeyDown={e => { if (e.key === "Enter") { e.preventDefault(); add(); } }}
          placeholder={placeholder}
          style={{
            flex: 1, padding: "8px 12px", border: "1px solid #E0E0E0",
            borderRadius: 6, fontSize: 13, color: "#111", background: "#FFF",
          }}
        />
        <Btn onClick={add} variant="outline" small>+ Adicionar</Btn>
      </div>
      {hint && <div style={{ fontSize: 11, color: "#BBB" }}>{hint}</div>}
      {values.length > 0 && (
        <div style={{ display: "flex", flexWrap: "wrap", gap: 6 }}>
          {values.map((item, i) => (
            <span key={i} style={{
              display: "inline-flex", alignItems: "center", gap: 6,
              background: "#F0F0F0", borderRadius: 4, padding: "5px 10px", fontSize: 13, color: "#333",
            }}>
              {item}
              <button
                onClick={() => onChange(values.filter((_, j) => j !== i))}
                style={{ background: "none", border: "none", cursor: "pointer", color: "#AAA", padding: 0, fontSize: 16, lineHeight: 1 }}
              >×</button>
            </span>
          ))}
        </div>
      )}
    </div>
  );
}

// ─── HOME VIEW ────────────────────────────────────────────────────────────────

function HomeView({ dnas, onNew, onEdit, onDelete, onGenerate }) {
  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 28 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <div>
          <h2 style={{ margin: 0, fontSize: 22, fontWeight: 800, letterSpacing: "-0.02em" }}>DNA de Marcas</h2>
          <div style={{ fontSize: 13, color: "#888", marginTop: 4 }}>
            {dnas.length === 0
              ? "Nenhuma marca cadastrada ainda"
              : `${dnas.length} marca${dnas.length !== 1 ? "s" : ""} salva${dnas.length !== 1 ? "s" : ""}`}
          </div>
        </div>
        <Btn onClick={onNew}>+ Nova Marca</Btn>
      </div>

      {dnas.length === 0 ? (
        <div style={{
          textAlign: "center", padding: "60px 20px",
          border: "2px dashed #DDD", borderRadius: 12, background: "#FFF",
        }}>
          <div style={{ fontSize: 42, marginBottom: 14 }}>🧬</div>
          <div style={{ fontWeight: 800, fontSize: 18, color: "#333", marginBottom: 8 }}>Cadastre o primeiro DNA</div>
          <div style={{ fontSize: 14, color: "#888", maxWidth: 340, margin: "0 auto 24px", lineHeight: 1.6 }}>
            O DNA é o perfil completo da marca que guia toda a criação de conteúdo —
            tom de voz, regras, produtos e exemplos aprovados.
          </div>
          <Btn onClick={onNew}>+ Cadastrar Primeira Marca</Btn>
        </div>
      ) : (
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(290px, 1fr))", gap: 14 }}>
          {dnas.map(dna => (
            <div key={dna.id} style={{
              background: "#FFF", border: "1px solid #E5E5E5",
              borderRadius: 10, padding: 20, display: "flex", flexDirection: "column", gap: 14,
            }}>
              <div>
                <div style={{ fontWeight: 800, fontSize: 16, letterSpacing: "-0.02em", color: "#111" }}>{dna.name}</div>
                {dna.segment && <div style={{ fontSize: 12, color: "#888", marginTop: 3 }}>{dna.segment}</div>}
              </div>

              <div style={{ display: "flex", gap: 18 }}>
                {[
                  { label: "Serviços", value: dna.services.length },
                  { label: "Exemplos", value: dna.examples.length },
                  { label: "Regras", value: dna.canSay.length + dna.cannotSay.length },
                ].map(s => (
                  <div key={s.label}>
                    <div style={{ fontSize: 18, fontWeight: 800, color: "#111" }}>{s.value}</div>
                    <div style={{ fontSize: 10, color: "#AAA", textTransform: "uppercase", letterSpacing: "0.06em" }}>{s.label}</div>
                  </div>
                ))}
              </div>

              {dna.voiceTags.length > 0 && (
                <div style={{ display: "flex", flexWrap: "wrap", gap: 4 }}>
                  {dna.voiceTags.slice(0, 4).map(t => (
                    <span key={t} style={{
                      fontSize: 11, background: "#F0F0F0",
                      borderRadius: 3, padding: "3px 8px", color: "#555",
                    }}>{t}</span>
                  ))}
                  {dna.voiceTags.length > 4 && (
                    <span style={{ fontSize: 11, color: "#AAA" }}>+{dna.voiceTags.length - 4}</span>
                  )}
                </div>
              )}

              <div style={{ fontSize: 11, color: "#CCC" }}>
                Atualizado em {new Date(dna.updatedAt).toLocaleDateString("pt-BR")}
              </div>

              <div style={{ display: "flex", gap: 8, borderTop: "1px solid #F0F0F0", paddingTop: 14 }}>
                <Btn onClick={() => onEdit(dna)} variant="ghost" small>Editar</Btn>
                <Btn onClick={() => onDelete(dna.id)} variant="danger" small>Excluir</Btn>
                <div style={{ flex: 1 }} />
                <Btn onClick={() => onGenerate(dna)} small>Gerar Conteúdo →</Btn>
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

// ─── DNA FORM VIEW ────────────────────────────────────────────────────────────

function DNAFormView({ dna, onSave, onCancel }) {
  const [form, setForm] = useState({ ...dna });
  const [exType, setExType] = useState("post");
  const [exText, setExText] = useState("");

  const set = (k, v) => setForm(f => ({ ...f, [k]: v }));
  const isNew = !dna._saved;
  const valid = form.name.trim() && form.description.trim();

  const addExample = () => {
    if (!exText.trim()) return;
    set("examples", [...form.examples, { type: exType, text: exText.trim() }]);
    setExText("");
  };

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 32 }}>
      {/* Header */}
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <div>
          <div style={{ fontSize: 11, color: "#AAA", textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: 4 }}>
            {isNew ? "Novo DNA" : "Editar DNA"}
          </div>
          <h2 style={{ margin: 0, fontSize: 22, fontWeight: 800, letterSpacing: "-0.02em" }}>
            {form.name || "Nova Marca"}
          </h2>
        </div>
        <div style={{ display: "flex", gap: 8 }}>
          <Btn onClick={onCancel} variant="ghost">Cancelar</Btn>
          <Btn onClick={() => onSave({ ...form, updatedAt: new Date().toISOString() })} disabled={!valid}>
            Salvar DNA
          </Btn>
        </div>
      </div>

      {/* 1. Identidade */}
      <Sec label="1. Identidade da Marca" desc="Informações objetivas sobre a empresa">
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
          <Inp label="Nome da marca" required value={form.name} onChange={v => set("name", v)} placeholder="Ex: Barbearia do Silva" />
          <Inp label="Segmento / Nicho" value={form.segment} onChange={v => set("segment", v)} placeholder="Ex: Barbearia masculina, alto padrão" />
        </div>
        <Txt
          label="Quem é a empresa" required
          value={form.description} onChange={v => set("description", v)} rows={4}
          placeholder="Descreva a empresa: o que vende, para quem, qual o diferencial, a história... Seja objetivo e completo."
        />
        <Txt
          label="Público-alvo"
          value={form.targetAudience} onChange={v => set("targetAudience", v)} rows={2}
          placeholder="Ex: Homens de 25 a 45 anos, classe média/alta, que valorizam cuidado pessoal e experiência premium."
        />
      </Sec>

      {/* 2. Tom de Voz */}
      <Sec label="2. Tom de Voz" desc="Como a marca fala com as pessoas">
        <div>
          <Lbl>Atributos do tom</Lbl>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
            {VOICE_OPTIONS.map(t => {
              const on = form.voiceTags.includes(t);
              return (
                <button
                  key={t}
                  onClick={() => set("voiceTags", on ? form.voiceTags.filter(x => x !== t) : [...form.voiceTags, t])}
                  style={{
                    padding: "6px 14px", borderRadius: 20,
                    border: `1.5px solid ${on ? "#111" : "#E0E0E0"}`,
                    background: on ? "#111" : "#FFF", color: on ? "#FFF" : "#666",
                    fontSize: 13, cursor: "pointer", fontFamily: "inherit", transition: "all 0.1s",
                  }}
                >
                  {t}
                </button>
              );
            })}
          </div>
        </div>
        <Txt
          label="Detalhe o tom de voz"
          value={form.voiceDescription} onChange={v => set("voiceDescription", v)} rows={3}
          placeholder="Como a marca fala? Usa gírias? É formal? Conta histórias? Usa humor? É direta? Usa primeira pessoa?"
        />
      </Sec>

      {/* 3. Regras de Conteúdo */}
      <Sec label="3. Regras de Conteúdo" desc="O que pode e o que não pode ser dito">
        <div>
          <Lbl>O que PODE ser abordado</Lbl>
          <ListInput
            values={form.canSay} onChange={v => set("canSay", v)}
            placeholder="Ex: Promoções, novidades, bastidores, depoimentos..."
            hint="Enter para adicionar"
          />
        </div>
        <div>
          <Lbl>O que NÃO PODE ser abordado</Lbl>
          <ListInput
            values={form.cannotSay} onChange={v => set("cannotSay", v)}
            placeholder="Ex: Comparar com concorrentes, mencionar preços, temas políticos..."
            hint="Enter para adicionar"
          />
        </div>
      </Sec>

      {/* 4. Produtos e Serviços */}
      <Sec label="4. Produtos e Serviços" desc="Lista completa do que a empresa oferece">
        <ListInput
          values={form.services} onChange={v => set("services", v)}
          placeholder="Ex: Corte social, Degradê, Barba completa, Hidratação..."
          hint="Enter para adicionar cada item"
        />
      </Sec>

      {/* 5. Exemplos Aprovados */}
      <Sec
        label="5. Exemplos de Conteúdo Aprovados"
        desc="Conteúdos que o cliente já aprovou — servem de referência de tom e estilo para a IA"
      >
        <div style={{
          background: "#FAFAFA", border: "1px solid #EBEBEB",
          borderRadius: 8, padding: 16, display: "flex", flexDirection: "column", gap: 12,
        }}>
          <div style={{ display: "flex", gap: 8 }}>
            {["post", "reel", "legenda", "copy"].map(t => (
              <button
                key={t} onClick={() => setExType(t)}
                style={{
                  padding: "5px 14px", borderRadius: 4,
                  border: `1px solid ${exType === t ? "#111" : "#DDD"}`,
                  background: exType === t ? "#111" : "#FFF",
                  color: exType === t ? "#FFF" : "#666",
                  fontSize: 12, cursor: "pointer", fontFamily: "inherit",
                }}
              >
                {t.charAt(0).toUpperCase() + t.slice(1)}
              </button>
            ))}
          </div>
          <textarea
            value={exText} onChange={e => setExText(e.target.value)} rows={4}
            placeholder={`Cole aqui um exemplo de ${exType} aprovado pelo cliente...`}
            style={{
              width: "100%", padding: "9px 12px", border: "1px solid #E0E0E0",
              borderRadius: 6, fontSize: 13, color: "#111", background: "#FFF",
              resize: "vertical", lineHeight: 1.6, fontFamily: "inherit",
            }}
          />
          <Btn onClick={addExample} variant="outline" small>+ Adicionar Exemplo</Btn>
        </div>

        {form.examples.length > 0 && (
          <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
            {form.examples.map((ex, i) => (
              <div key={i} style={{
                background: "#FFF", border: "1px solid #EBEBEB", borderRadius: 6,
                padding: "12px 14px", display: "flex", gap: 12, alignItems: "flex-start",
              }}>
                <span style={{
                  fontSize: 10, fontWeight: 800, background: "#111", color: "#FFF",
                  borderRadius: 3, padding: "3px 7px", flexShrink: 0,
                  textTransform: "uppercase", letterSpacing: "0.06em", marginTop: 1,
                }}>
                  {ex.type}
                </span>
                <span style={{ flex: 1, fontSize: 13, color: "#444", lineHeight: 1.55, whiteSpace: "pre-wrap" }}>{ex.text}</span>
                <button
                  onClick={() => set("examples", form.examples.filter((_, j) => j !== i))}
                  style={{ background: "none", border: "none", color: "#CCC", cursor: "pointer", fontSize: 18, lineHeight: 1, padding: 0, flexShrink: 0 }}
                >×</button>
              </div>
            ))}
          </div>
        )}
      </Sec>

      {/* Footer */}
      <div style={{ display: "flex", justifyContent: "space-between", borderTop: "1px solid #F0F0F0", paddingTop: 20 }}>
        <Btn onClick={onCancel} variant="ghost">← Cancelar</Btn>
        <Btn onClick={() => onSave({ ...form, updatedAt: new Date().toISOString() })} disabled={!valid}>
          Salvar DNA da Marca
        </Btn>
      </div>
    </div>
  );
}

// ─── GENERATOR VIEW ───────────────────────────────────────────────────────────

function GeneratorView({ dnas, initialDNA, onGenerate, generating, onBack }) {
  const [selectedId, setSelectedId] = useState(initialDNA?.id || dnas[0]?.id || null);
  const [postCount, setPostCount] = useState(4);
  const [reelCount, setReelCount] = useState(2);
  const [topics, setTopics] = useState([]);

  const selectedDNA = dnas.find(d => d.id === selectedId) || null;
  const total = postCount + reelCount;

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 28 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <div>
          <h2 style={{ margin: 0, fontSize: 22, fontWeight: 800, letterSpacing: "-0.02em" }}>Gerar Conteúdo</h2>
          <div style={{ fontSize: 13, color: "#888", marginTop: 4 }}>Configure a pauta e gere com IA</div>
        </div>
        <Btn onClick={onBack} variant="ghost">← Voltar</Btn>
      </div>

      {/* 1. Select DNA */}
      <Sec label="1. Selecionar Marca">
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(200px, 1fr))", gap: 10 }}>
          {dnas.map(dna => (
            <button
              key={dna.id} onClick={() => setSelectedId(dna.id)}
              style={{
                textAlign: "left", padding: "14px 16px", borderRadius: 8,
                border: `2px solid ${selectedId === dna.id ? "#111" : "#E5E5E5"}`,
                background: selectedId === dna.id ? "#111" : "#FFF",
                color: selectedId === dna.id ? "#FFF" : "#111",
                cursor: "pointer", fontFamily: "inherit", transition: "all 0.1s",
              }}
            >
              <div style={{ fontWeight: 700, fontSize: 14 }}>{dna.name}</div>
              {dna.segment && <div style={{ fontSize: 12, opacity: 0.6, marginTop: 2 }}>{dna.segment}</div>}
            </button>
          ))}
        </div>

        {selectedDNA && (
          <div style={{ background: "#F5F5F5", borderRadius: 6, padding: "10px 14px", display: "flex", gap: 24 }}>
            {[
              { l: "Tom de voz", v: selectedDNA.voiceTags.slice(0, 3).join(", ") || "—" },
              { l: "Serviços", v: `${selectedDNA.services.length} cadastrados` },
              { l: "Exemplos", v: `${selectedDNA.examples.length} aprovados` },
            ].map(s => (
              <div key={s.l}>
                <div style={{ fontSize: 10, color: "#999", textTransform: "uppercase", letterSpacing: "0.06em" }}>{s.l}</div>
                <div style={{ fontSize: 13, fontWeight: 600, color: "#333", marginTop: 2 }}>{s.v}</div>
              </div>
            ))}
          </div>
        )}
      </Sec>

      {/* 2. Quantities */}
      <Sec label="2. Quantidade de Conteúdos">
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 24 }}>
          <div>
            <Lbl>Posts para Feed</Lbl>
            <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
              {[1, 2, 3, 4, 5, 6, 8, 10].map(n => (
                <button
                  key={n} onClick={() => setPostCount(n)}
                  style={{
                    width: 44, height: 44, borderRadius: 6,
                    border: `1.5px solid ${postCount === n ? "#111" : "#E0E0E0"}`,
                    background: postCount === n ? "#111" : "#FFF",
                    color: postCount === n ? "#FFF" : "#666",
                    fontWeight: 700, fontSize: 15, cursor: "pointer", fontFamily: "inherit",
                  }}
                >{n}</button>
              ))}
            </div>
          </div>
          <div>
            <Lbl>Reels</Lbl>
            <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
              {[0, 1, 2, 3, 4, 5].map(n => (
                <button
                  key={n} onClick={() => setReelCount(n)}
                  style={{
                    width: 44, height: 44, borderRadius: 6,
                    border: `1.5px solid ${reelCount === n ? "#111" : "#E0E0E0"}`,
                    background: reelCount === n ? "#111" : "#FFF",
                    color: reelCount === n ? "#FFF" : "#666",
                    fontWeight: 700, fontSize: 15, cursor: "pointer", fontFamily: "inherit",
                  }}
                >{n}</button>
              ))}
            </div>
          </div>
        </div>
        <div style={{ fontSize: 13, color: "#888" }}>
          Total: <strong style={{ color: "#111" }}>{total} conteúdo{total !== 1 ? "s" : ""}</strong>
          {" "}— {postCount} post{postCount !== 1 ? "s" : ""} + {reelCount} reel{reelCount !== 1 ? "s" : ""}
        </div>
      </Sec>

      {/* 3. Specific Topics */}
      <Sec
        label="3. Tópicos Específicos (opcional)"
        desc="Se o cliente pediu temas ou assuntos concretos, indique aqui. Caso contrário, a IA escolhe baseada no DNA."
      >
        <ListInput
          values={topics} onChange={setTopics}
          placeholder="Ex: Promoção de agosto, Dia dos Pais, lançamento do produto X..."
          hint="Enter para adicionar. Deixe vazio para a IA decidir com base no DNA."
        />
      </Sec>

      {/* Generate */}
      <div style={{ display: "flex", justifyContent: "flex-end", gap: 12, borderTop: "1px solid #F0F0F0", paddingTop: 20 }}>
        <Btn onClick={onBack} variant="ghost">← Voltar</Btn>
        <Btn
          onClick={() => onGenerate({ dna: selectedDNA, postCount, reelCount, topics })}
          disabled={!selectedDNA || generating || total === 0}
        >
          {generating ? "Gerando..." : `✦ Gerar ${total} Conteúdo${total !== 1 ? "s" : ""}`}
        </Btn>
      </div>
    </div>
  );
}

// ─── PREVIEW VIEW ─────────────────────────────────────────────────────────────

function PreviewView({ dna, content, onBack, onNewGeneration }) {
  const [downloading, setDownloading] = useState(false);

  const handleDownload = async () => {
    setDownloading(true);
    try { await downloadWord(dna, content); }
    catch (e) { console.error(e); alert("Erro ao gerar o documento Word. Tente novamente."); }
    setDownloading(false);
  };

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: 28 }}>
      {/* Header */}
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
        <div>
          <div style={{ fontSize: 11, color: "#AAA", textTransform: "uppercase", letterSpacing: "0.08em", marginBottom: 4 }}>
            Pauta gerada
          </div>
          <h2 style={{ margin: 0, fontSize: 22, fontWeight: 800, letterSpacing: "-0.02em" }}>{dna.name}</h2>
          <div style={{ fontSize: 13, color: "#888", marginTop: 4 }}>
            {content.posts.length} post{content.posts.length !== 1 ? "s" : ""}
            {" "}+ {content.reels.length} reel{content.reels.length !== 1 ? "s" : ""}
          </div>
        </div>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
          <Btn onClick={onBack} variant="ghost" small>← Voltar</Btn>
          <Btn onClick={onNewGeneration} variant="outline" small>Nova Pauta</Btn>
          <Btn onClick={handleDownload} disabled={downloading}>
            {downloading ? "Gerando..." : "↓ Baixar Word"}
          </Btn>
        </div>
      </div>

      {/* Posts */}
      {content.posts.length > 0 && (
        <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
          <div style={{ borderBottom: "2px solid #111", paddingBottom: 8 }}>
            <div style={{ fontWeight: 800, fontSize: 12, textTransform: "uppercase", letterSpacing: "0.1em" }}>
              Posts para Feed — {content.posts.length}
            </div>
          </div>

          {content.posts.map((post, i) => (
            <div key={i} style={{
              background: "#FFF", border: "1px solid #E5E5E5",
              borderRadius: 10, overflow: "hidden",
            }}>
              <div style={{
                background: "#111", color: "#FFF", padding: "9px 18px",
                fontWeight: 800, fontSize: 11, letterSpacing: "0.12em", textTransform: "uppercase",
              }}>
                Post {String(i + 1).padStart(2, "0")}
              </div>
              <div style={{ padding: "20px 20px", display: "flex", flexDirection: "column", gap: 18 }}>
                <div>
                  <Lbl>Copy da Imagem</Lbl>
                  <div style={{
                    background: "#F8F8F8", border: "1px solid #EBEBEB", borderRadius: 6,
                    padding: "14px 18px", fontSize: 20, fontWeight: 800, color: "#111",
                    letterSpacing: "-0.02em", lineHeight: 1.3,
                  }}>
                    "{post.imageCopy}"
                  </div>
                </div>
                <div>
                  <Lbl>Legenda / Caption</Lbl>
                  <div style={{ fontSize: 14, color: "#333", lineHeight: 1.75, whiteSpace: "pre-wrap" }}>{post.caption}</div>
                </div>
                <div style={{
                  borderTop: "1px solid #F0F0F0", paddingTop: 12,
                  display: "flex", gap: 10, alignItems: "flex-start",
                }}>
                  <span style={{
                    fontSize: 10, fontWeight: 700, color: "#AAA",
                    textTransform: "uppercase", letterSpacing: "0.1em", flexShrink: 0, paddingTop: 2,
                  }}>CTA</span>
                  <span style={{ fontSize: 14, fontWeight: 600, color: "#444" }}>{post.cta}</span>
                </div>
              </div>
            </div>
          ))}
        </div>
      )}

      {/* Reels */}
      {content.reels.length > 0 && (
        <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
          <div style={{ borderBottom: "2px solid #111", paddingBottom: 8 }}>
            <div style={{ fontWeight: 800, fontSize: 12, textTransform: "uppercase", letterSpacing: "0.1em" }}>
              Reels — {content.reels.length}
            </div>
          </div>

          {content.reels.map((reel, i) => (
            <div key={i} style={{
              background: "#FFF", border: "1px solid #E5E5E5",
              borderRadius: 10, overflow: "hidden",
            }}>
              <div style={{
                background: "#333", color: "#FFF", padding: "9px 18px",
                fontWeight: 800, fontSize: 11, letterSpacing: "0.12em", textTransform: "uppercase",
              }}>
                Reel {String(i + 1).padStart(2, "0")}
              </div>
              <div style={{ padding: "20px 20px", display: "flex", flexDirection: "column", gap: 18 }}>
                <div>
                  <Lbl>Hook — Primeiros 3 Segundos</Lbl>
                  <div style={{
                    background: "#F8F8F8", border: "1px solid #EBEBEB", borderRadius: 6,
                    padding: "14px 18px", fontSize: 17, fontWeight: 700,
                    color: "#111", fontStyle: "italic", lineHeight: 1.4,
                  }}>
                    "{reel.hook}"
                  </div>
                </div>
                <div>
                  <Lbl>Roteiro Completo</Lbl>
                  <div style={{
                    fontSize: 14, color: "#333", lineHeight: 1.8,
                    whiteSpace: "pre-wrap", background: "#FAFAFA",
                    border: "1px solid #F0F0F0", borderRadius: 6, padding: "14px 16px",
                  }}>{reel.script}</div>
                </div>
                <div>
                  <Lbl>Legenda / Caption</Lbl>
                  <div style={{ fontSize: 14, color: "#333", lineHeight: 1.75, whiteSpace: "pre-wrap" }}>{reel.caption}</div>
                </div>
              </div>
            </div>
          ))}
        </div>
      )}

      {/* Bottom actions */}
      <div style={{
        display: "flex", justifyContent: "center", gap: 12,
        borderTop: "1px solid #F0F0F0", paddingTop: 24,
      }}>
        <Btn onClick={onNewGeneration} variant="outline">Gerar Nova Pauta</Btn>
        <Btn onClick={handleDownload} disabled={downloading}>
          {downloading ? "Gerando Word..." : "↓ Baixar Word (.docx)"}
        </Btn>
      </div>
    </div>
  );
}

// ─── APP ──────────────────────────────────────────────────────────────────────

export default function App() {
  const [dnas, setDNAs] = useState([]);
  const [view, setView] = useState("home");
  const [editingDNA, setEditingDNA] = useState(null);
  const [genDNA, setGenDNA] = useState(null);
  const [content, setContent] = useState(null);
  const [generating, setGenerating] = useState(false);
  const [error, setError] = useState(null);

  useEffect(() => { setDNAs(loadDNAs()); }, []);

  const persist = (list) => { setDNAs(list); saveDNAs(list); };

  const handleSaveDNA = (dna) => {
    const list = dnas.find(d => d.id === dna.id)
      ? dnas.map(d => d.id === dna.id ? dna : d)
      : [...dnas, dna];
    persist(list);
    setView("home");
  };

  const handleDeleteDNA = (id) => {
    if (!confirm("Tem certeza que deseja excluir este DNA?")) return;
    persist(dnas.filter(d => d.id !== id));
  };

  const handleGenerate = async ({ dna, postCount, reelCount, topics }) => {
    setGenerating(true);
    setError(null);
    setGenDNA(dna);
    setView("loading");
    try {
      const res = await fetch("/api/generate-content", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ dna, postCount, reelCount, specificTopics: topics }),
      });
      if (!res.ok) throw new Error(await res.text());
      const data = await res.json();
      if (data.error) throw new Error(data.error);
      setContent(data);
      setView("preview");
    } catch (e) {
      console.error(e);
      setError(`Erro ao gerar conteúdo: ${e.message}`);
      setView("generator");
    }
    setGenerating(false);
  };

  return (
    <>
      <style>{css}</style>
      <div style={{ minHeight: "100vh", background: "#F5F5F5" }}>

        {/* Header */}
        <div style={{ background: "#FFF", borderBottom: "1px solid #E5E5E5" }}>
          <div style={{
            maxWidth: 920, margin: "0 auto", padding: "0 32px",
            display: "flex", justifyContent: "space-between", alignItems: "center", height: 56,
          }}>
            <button
              onClick={() => setView("home")}
              style={{
                background: "none", border: "none", cursor: "pointer",
                padding: 0, display: "flex", alignItems: "center", gap: 10,
              }}
            >
              <div style={{ width: 8, height: 8, background: "#111", borderRadius: "50%" }} />
              <span style={{ fontWeight: 800, fontSize: 15, letterSpacing: "-0.02em", color: "#111" }}>
                D.UM CRIATIVO
              </span>
            </button>
            <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
              {view !== "generator" && view !== "loading" && view !== "preview" && dnas.length > 0 && (
                <Btn onClick={() => { setGenDNA(null); setView("generator"); }} variant="outline" small>
                  Gerar Conteúdo
                </Btn>
              )}
              {view === "home" && (
                <Btn onClick={() => { setEditingDNA(emptyDNA()); setView("dna"); }} small>
                  + Nova Marca
                </Btn>
              )}
            </div>
          </div>
        </div>

        {/* Content */}
        <div style={{ maxWidth: 920, margin: "0 auto", padding: "36px 32px" }}>

          {error && (
            <div style={{
              background: "#FEF2F2", border: "1px solid #FECACA",
              borderRadius: 8, padding: "12px 16px", marginBottom: 20,
              fontSize: 13, color: "#B91C1C", display: "flex", justifyContent: "space-between", alignItems: "center",
            }}>
              <span>{error}</span>
              <button
                onClick={() => setError(null)}
                style={{ background: "none", border: "none", color: "#B91C1C", cursor: "pointer", fontWeight: 700, fontSize: 16 }}
              >×</button>
            </div>
          )}

          {view === "home" && (
            <HomeView
              dnas={dnas}
              onNew={() => { setEditingDNA(emptyDNA()); setView("dna"); }}
              onEdit={(dna) => { setEditingDNA({ ...dna, _saved: true }); setView("dna"); }}
              onDelete={handleDeleteDNA}
              onGenerate={(dna) => { setGenDNA(dna); setView("generator"); }}
            />
          )}

          {view === "dna" && editingDNA && (
            <DNAFormView
              dna={editingDNA}
              onSave={handleSaveDNA}
              onCancel={() => setView("home")}
            />
          )}

          {view === "generator" && (
            <GeneratorView
              dnas={dnas}
              initialDNA={genDNA}
              onGenerate={handleGenerate}
              generating={generating}
              onBack={() => setView("home")}
            />
          )}

          {view === "loading" && (
            <div style={{ textAlign: "center", padding: "80px 20px" }}>
              <div style={{
                width: 36, height: 36, border: "3px solid #E5E5E5", borderTopColor: "#111",
                borderRadius: "50%", animation: "spin 0.8s linear infinite", margin: "0 auto 20px",
              }} />
              <div style={{ fontWeight: 800, fontSize: 18, color: "#111", marginBottom: 8 }}>
                Gerando conteúdo...
              </div>
              <div style={{ fontSize: 14, color: "#888" }}>
                A IA está criando a pauta para <strong>{genDNA?.name}</strong>.
                Isso pode levar alguns segundos.
              </div>
            </div>
          )}

          {view === "preview" && content && genDNA && (
            <PreviewView
              dna={genDNA}
              content={content}
              onBack={() => setView("generator")}
              onNewGeneration={() => setView("generator")}
            />
          )}
        </div>
      </div>
    </>
  );
}

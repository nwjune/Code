import { useState, useEffect } from "react";
import * as XLSX from "xlsx";

const questions = [
  { id: "q1", category: "수업 내용",   text: "수업 주제가 나의 학습이나 진로 탐구에 도움이 되었나요?" },
  { id: "q2", category: "수업 내용",   text: "발표 준비에 필요한 내용(구성, 표현, 논리 전개 등)을 충분히 배웠나요?" },
  { id: "q3", category: "수업 내용",   text: "수업 난이도가 나의 영어 수준에 적절했나요?" },
  { id: "q4", category: "발표 지도",   text: "선생님의 피드백이 내 발표 실력 향상에 도움이 되었나요?" },
  { id: "q5", category: "발표 지도",   text: "발표 전 연습 시간과 지도 방식이 충분하고 효과적이었나요?" },
  { id: "q6", category: "발표 지도",   text: "선생님이 발음, 표현, 태도 등 구체적인 부분까지 짚어주셨나요?" },
  { id: "q7", category: "참여 & 성장", text: "수업에 적극적으로 참여할 수 있는 분위기였나요?" },
  { id: "q8", category: "참여 & 성장", text: "이 수업을 통해 영어로 말하고 발표하는 자신감이 생겼나요?" },
  { id: "q9", category: "전반",        text: "English Presentation 1 수업에 전반적으로 만족하나요?" },
];

const ratingLabels = ["매우 불만족", "불만족", "보통", "만족", "매우 만족"];
const categories = ["수업 내용", "발표 지도", "참여 & 성장", "전반"];
const categoryColors = {
  "수업 내용":   { bg: "#EEF4FF", badge: "#3B6FE8" },
  "발표 지도":   { bg: "#FFF4EE", badge: "#E8733B" },
  "참여 & 성장": { bg: "#EEFAF4", badge: "#2EA86D" },
  "전반":        { bg: "#F5F0FF", badge: "#7B4FD4" },
};

const STORAGE_KEY = "ep1_survey_responses";

function loadResponses() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    return raw ? JSON.parse(raw) : [];
  } catch { return []; }
}

function saveResponse(entry) {
  const all = loadResponses();
  all.push(entry);
  localStorage.setItem(STORAGE_KEY, JSON.stringify(all));
  return all;
}

function clearResponses() {
  localStorage.removeItem(STORAGE_KEY);
}

function downloadExcel(responses) {
  const headers = [
    "제출일시", "학년", "이름",
    ...questions.map((q) => `[${q.category}] ${q.text}`),
    "평균 만족도", "추천 여부", "좋았던 점", "개선할 점",
  ];

  const rows = responses.map((r) => [
    r.submittedAt,
    r.grade || "(미입력)",
    r.name  || "(무기명)",
    ...questions.map((q) => r.ratings[q.id] ?? ""),
    r.avgScore,
    r.recommend ?? "(미응답)",
    r.goodPoint    || "",
    r.improvePoint || "",
  ]);

  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);

  // 열 너비 자동 설정
  ws["!cols"] = headers.map((h, i) => ({
    wch: i < 3 ? 14 : i >= headers.length - 2 ? 40 : Math.max(h.length, 12),
  }));

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "만족도 결과");
  XLSX.writeFile(wb, `EP1_만족도조사_${new Date().toLocaleDateString("ko-KR").replace(/\s/g,"")}.xlsx`);
}

// ── 관리자 패널 ──────────────────────────────────────────────────────────────
function AdminPanel({ onClose }) {
  const [responses, setResponses] = useState(loadResponses());

  const handleDownload = () => {
    if (responses.length === 0) { alert("저장된 응답이 없어요."); return; }
    downloadExcel(responses);
  };

  const handleClear = () => {
    if (!window.confirm(`응답 ${responses.length}건을 모두 삭제할까요? 되돌릴 수 없어요.`)) return;
    clearResponses();
    setResponses([]);
  };

  return (
    <div style={ap.overlay}>
      <div style={ap.panel}>
        <div style={ap.header}>
          <span style={ap.title}>📊 응답 관리</span>
          <button style={ap.closeBtn} onClick={onClose}>✕</button>
        </div>

        <div style={ap.statRow}>
          <div style={ap.statBox}>
            <span style={ap.statNum}>{responses.length}</span>
            <span style={ap.statLabel}>총 응답 수</span>
          </div>
          <div style={ap.statBox}>
            <span style={ap.statNum}>
              {responses.length > 0
                ? (responses.reduce((s, r) => s + parseFloat(r.avgScore), 0) / responses.length).toFixed(1)
                : "-"}
            </span>
            <span style={ap.statLabel}>평균 만족도</span>
          </div>
          <div style={ap.statBox}>
            <span style={ap.statNum}>
              {responses.length > 0
                ? Math.round(responses.filter(r => r.recommend === "예").length / responses.length * 100) + "%"
                : "-"}
            </span>
            <span style={ap.statLabel}>추천율</span>
          </div>
        </div>

        {responses.length > 0 && (
          <div style={ap.listWrap}>
            {responses.map((r, i) => (
              <div key={i} style={ap.row}>
                <span style={ap.rowIdx}>{i + 1}</span>
                <span style={ap.rowName}>{r.name || "익명"} · {r.grade || "-"}</span>
                <span style={ap.rowScore}>★ {r.avgScore}</span>
                <span style={ap.rowDate}>{r.submittedAt.slice(0, 10)}</span>
              </div>
            ))}
          </div>
        )}
        {responses.length === 0 && (
          <p style={ap.empty}>아직 제출된 응답이 없어요.</p>
        )}

        <div style={ap.btnRow}>
          <button style={ap.dlBtn} onClick={handleDownload}>⬇ 엑셀 다운로드</button>
          {responses.length > 0 && (
            <button style={ap.clearBtn} onClick={handleClear}>🗑 전체 삭제</button>
          )}
        </div>
      </div>
    </div>
  );
}

// ── 메인 설문 ────────────────────────────────────────────────────────────────
export default function Survey() {
  const [studentName, setStudentName]     = useState("");
  const [grade, setGrade]                 = useState("");
  const [ratings, setRatings]             = useState({});
  const [goodPoint, setGoodPoint]         = useState("");
  const [improvePoint, setImprovePoint]   = useState("");
  const [recommend, setRecommend]         = useState(null);
  const [submitted, setSubmitted]         = useState(false);
  const [hoveredRating, setHoveredRating] = useState({});
  const [showAdmin, setShowAdmin]         = useState(false);
  const [responseCount, setResponseCount] = useState(0);

  useEffect(() => { setResponseCount(loadResponses().length); }, []);

  const totalAnswered = Object.keys(ratings).length;
  const progress = Math.round((totalAnswered / questions.length) * 100);

  const avgScore = totalAnswered > 0
    ? (Object.values(ratings).reduce((a, b) => a + b, 0) / totalAnswered).toFixed(1)
    : null;

  const handleSubmit = () => {
    if (totalAnswered < questions.length) { alert("모든 별점 항목에 응답해 주세요."); return; }
    const entry = {
      submittedAt: new Date().toLocaleString("ko-KR"),
      name: studentName,
      grade,
      ratings,
      avgScore,
      recommend,
      goodPoint,
      improvePoint,
    };
    const all = saveResponse(entry);
    setResponseCount(all.length);
    setSubmitted(true);
  };

  const reset = () => {
    setSubmitted(false); setRatings({}); setGoodPoint(""); setImprovePoint("");
    setRecommend(null); setStudentName(""); setGrade("");
  };

  const groupedQuestions = categories.map((cat) => ({
    category: cat,
    items: questions.filter((q) => q.category === cat),
  }));

  if (submitted) {
    return (
      <div style={styles.page}>
        {showAdmin && <AdminPanel onClose={() => setShowAdmin(false)} />}
        <div style={styles.card}>
          <div style={styles.successIcon}>✓</div>
          <h2 style={styles.successTitle}>제출 완료!</h2>
          <p style={styles.successSub}>
            솔직한 의견 감사해요. 더 나은 수업을 만드는 데 꼭 반영할게요.
          </p>
          <div style={styles.scoreBox}>
            <span style={styles.scoreNum}>{avgScore}</span>
            <span style={styles.scoreOf}> / 5.0</span>
            <p style={styles.scoreLabel}>평균 만족도</p>
          </div>
          <p style={styles.countNote}>지금까지 {responseCount}명이 응답했어요</p>
          <button style={styles.resetBtn} onClick={reset}>다음 학생 응답하기</button>
          <button style={{ ...styles.resetBtn, marginTop: 8, background: "#EEF4FF", color: "#3B6FE8" }}
            onClick={() => setShowAdmin(true)}>
            📊 응답 관리 · 엑셀 다운로드
          </button>
        </div>
      </div>
    );
  }

  return (
    <div style={styles.page}>
      {showAdmin && <AdminPanel onClose={() => setShowAdmin(false)} />}

      {/* Header */}
      <div style={styles.header}>
        <div style={styles.headerTag}>방과후 수업 만족도 조사</div>
        <h1 style={styles.headerTitle}>English Presentation 1</h1>
        <p style={styles.headerSub}>여러분의 솔직한 의견이 더 좋은 수업을 만듭니다 🎤</p>
        <button style={styles.adminBtn} onClick={() => setShowAdmin(true)}>
          📊 응답 관리 ({responseCount}건)
        </button>
      </div>

      <div style={styles.card}>
        {/* Progress */}
        <div style={styles.progressWrap}>
          <div style={styles.progressTop}>
            <span style={styles.progressText}>응답 진행률</span>
            <span style={styles.progressPct}>{progress}%</span>
          </div>
          <div style={styles.progressBar}>
            <div style={{ ...styles.progressFill, width: `${progress}%` }} />
          </div>
        </div>

        {/* Basic Info */}
        <section style={styles.section}>
          <h2 style={styles.sectionTitle}>기본 정보</h2>
          <div style={styles.infoGrid}>
            <div style={styles.fieldWrap}>
              <label style={styles.label}>학년</label>
              <select style={styles.select} value={grade} onChange={(e) => setGrade(e.target.value)}>
                <option value="">선택</option>
                {["1학년", "2학년", "3학년"].map((g) => <option key={g}>{g}</option>)}
              </select>
            </div>
            <div style={styles.fieldWrap}>
              <label style={styles.label}>이름 <span style={styles.optional}>(선택)</span></label>
              <input style={styles.input} placeholder="무기명 제출 가능"
                value={studentName} onChange={(e) => setStudentName(e.target.value)} />
            </div>
          </div>
        </section>

        {/* Rating Questions */}
        {groupedQuestions.map(({ category, items }) => {
          const colors = categoryColors[category];
          return (
            <section key={category} style={styles.section}>
              <div style={styles.catHeader}>
                <span style={{ ...styles.catBadge, background: colors.bg, color: colors.badge }}>
                  {category}
                </span>
              </div>
              <div style={styles.questionList}>
                {items.map((q) => (
                  <div key={q.id} style={styles.questionCard}>
                    <p style={styles.questionText}>{q.text}</p>
                    <div style={styles.stars}>
                      {[1, 2, 3, 4, 5].map((star) => {
                        const isActive = ratings[q.id] >= star || (hoveredRating[q.id] || 0) >= star;
                        return (
                          <button key={star}
                            style={{ ...styles.star, color: isActive ? colors.badge : "#D1D5DB",
                              transform: hoveredRating[q.id] === star ? "scale(1.2)" : "scale(1)" }}
                            onMouseEnter={() => setHoveredRating((h) => ({ ...h, [q.id]: star }))}
                            onMouseLeave={() => setHoveredRating((h) => ({ ...h, [q.id]: 0 }))}
                            onClick={() => setRatings((r) => ({ ...r, [q.id]: star }))}>★</button>
                        );
                      })}
                      {ratings[q.id] && (
                        <span style={{ ...styles.ratingLabel, color: colors.badge }}>
                          {ratingLabels[ratings[q.id] - 1]}
                        </span>
                      )}
                    </div>
                  </div>
                ))}
              </div>
            </section>
          );
        })}

        {/* Recommend */}
        <section style={styles.section}>
          <h2 style={styles.sectionTitle}>추천 의향</h2>
          <p style={styles.questionText}>이 수업을 친구에게 추천하겠나요?</p>
          <div style={styles.yesNoWrap}>
            {["예", "아니요"].map((opt) => (
              <button key={opt}
                style={{ ...styles.yesNoBtn,
                  background: recommend === opt ? "#1E3A8A" : "#F9FAFB",
                  color: recommend === opt ? "#fff" : "#374151",
                  borderColor: recommend === opt ? "#1E3A8A" : "#E5E7EB" }}
                onClick={() => setRecommend(opt)}>
                {opt === "예" ? "👍 추천할게요" : "👎 아직은 아니에요"}
              </button>
            ))}
          </div>
        </section>

        {/* Open-ended */}
        <section style={styles.section}>
          <h2 style={styles.sectionTitle}>자유 의견</h2>
          <p style={{ ...styles.questionText, marginBottom: 4 }}>👍 가장 좋았던 점은 무엇인가요?</p>
          <textarea style={styles.textarea} rows={3}
            placeholder="예) 발표 후 선생님 피드백이 구체적이어서 도움이 많이 됐어요."
            value={goodPoint} onChange={(e) => setGoodPoint(e.target.value)} />
          <p style={{ ...styles.questionText, marginTop: 16, marginBottom: 4 }}>🔧 개선됐으면 하는 점이 있다면 알려주세요.</p>
          <textarea style={styles.textarea} rows={3}
            placeholder="예) 발표 주제를 직접 고를 수 있었으면 좋겠어요."
            value={improvePoint} onChange={(e) => setImprovePoint(e.target.value)} />
        </section>

        {/* Submit */}
        <button
          style={{ ...styles.submitBtn,
            opacity: totalAnswered < questions.length ? 0.55 : 1,
            cursor: totalAnswered < questions.length ? "not-allowed" : "pointer" }}
          onClick={handleSubmit}>
          설문 제출하기 →
        </button>
        {totalAnswered < questions.length && (
          <p style={styles.hint}>별점 항목 {questions.length - totalAnswered}개가 남았어요</p>
        )}
      </div>

      <p style={styles.footer}>수집된 의견은 수업 개선 목적으로만 활용됩니다.</p>
    </div>
  );
}

// ── Styles ───────────────────────────────────────────────────────────────────
const styles = {
  page: { minHeight: "100vh", background: "linear-gradient(160deg,#EEF4FF 0%,#F5F0FF 100%)",
    padding: "32px 16px 48px", fontFamily: "'Pretendard','Apple SD Gothic Neo',sans-serif", boxSizing: "border-box" },
  header: { textAlign: "center", marginBottom: 28 },
  headerTag: { display: "inline-block", background: "#1E3A8A", color: "#fff", fontSize: 11,
    fontWeight: 700, letterSpacing: 2, padding: "4px 12px", borderRadius: 20, marginBottom: 10 },
  headerTitle: { fontSize: 26, fontWeight: 800, color: "#111827", margin: "0 0 8px", letterSpacing: -0.5 },
  headerSub: { fontSize: 13, color: "#6B7280", margin: "0 0 12px" },
  adminBtn: { display: "inline-block", background: "#fff", border: "1.5px solid #E5E7EB",
    borderRadius: 20, padding: "6px 14px", fontSize: 12, fontWeight: 600, color: "#374151",
    cursor: "pointer", boxShadow: "0 1px 4px rgba(0,0,0,0.06)" },
  card: { maxWidth: 600, margin: "0 auto", background: "#fff", borderRadius: 20,
    padding: "28px 24px", boxShadow: "0 4px 32px rgba(30,58,138,0.08)" },
  progressWrap: { marginBottom: 28 },
  progressTop: { display: "flex", justifyContent: "space-between", marginBottom: 6 },
  progressText: { fontSize: 12, color: "#6B7280", fontWeight: 600 },
  progressPct: { fontSize: 12, color: "#1E3A8A", fontWeight: 700 },
  progressBar: { height: 6, background: "#E5E7EB", borderRadius: 99, overflow: "hidden" },
  progressFill: { height: "100%", background: "linear-gradient(90deg,#3B6FE8,#7B4FD4)", borderRadius: 99, transition: "width 0.4s ease" },
  section: { marginBottom: 28, paddingBottom: 24, borderBottom: "1px solid #F3F4F6" },
  sectionTitle: { fontSize: 15, fontWeight: 700, color: "#111827", margin: "0 0 14px" },
  infoGrid: { display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12 },
  fieldWrap: { display: "flex", flexDirection: "column", gap: 5 },
  label: { fontSize: 12, fontWeight: 600, color: "#374151" },
  optional: { fontWeight: 400, color: "#9CA3AF" },
  input: { border: "1.5px solid #E5E7EB", borderRadius: 10, padding: "9px 12px", fontSize: 13, color: "#111827", outline: "none" },
  select: { border: "1.5px solid #E5E7EB", borderRadius: 10, padding: "9px 12px", fontSize: 13, color: "#111827", background: "#fff", outline: "none" },
  catHeader: { marginBottom: 12 },
  catBadge: { display: "inline-block", fontSize: 11, fontWeight: 700, padding: "3px 10px", borderRadius: 20, letterSpacing: 0.5 },
  questionList: { display: "flex", flexDirection: "column", gap: 12 },
  questionCard: { background: "#F9FAFB", borderRadius: 12, padding: "14px 16px" },
  questionText: { fontSize: 13, color: "#374151", margin: "0 0 10px", fontWeight: 500, lineHeight: 1.6 },
  stars: { display: "flex", alignItems: "center", gap: 2 },
  star: { fontSize: 26, background: "none", border: "none", cursor: "pointer", padding: "0 2px", transition: "transform 0.15s,color 0.15s", lineHeight: 1 },
  ratingLabel: { fontSize: 11, fontWeight: 600, marginLeft: 6 },
  yesNoWrap: { display: "flex", gap: 12, marginTop: 12 },
  yesNoBtn: { flex: 1, padding: "12px", border: "1.5px solid", borderRadius: 12, fontSize: 13, fontWeight: 600, cursor: "pointer", transition: "all 0.2s" },
  textarea: { width: "100%", border: "1.5px solid #E5E7EB", borderRadius: 12, padding: "12px", fontSize: 13,
    color: "#374151", resize: "vertical", outline: "none", lineHeight: 1.6, boxSizing: "border-box", fontFamily: "inherit" },
  submitBtn: { width: "100%", background: "linear-gradient(135deg,#1E3A8A,#7B4FD4)", color: "#fff",
    border: "none", borderRadius: 14, padding: "16px", fontSize: 15, fontWeight: 700, letterSpacing: 0.3, transition: "opacity 0.2s", cursor: "pointer" },
  hint: { textAlign: "center", fontSize: 12, color: "#9CA3AF", marginTop: 8 },
  footer: { textAlign: "center", fontSize: 11, color: "#9CA3AF", marginTop: 20 },
  successIcon: { width: 64, height: 64, background: "linear-gradient(135deg,#1E3A8A,#7B4FD4)",
    borderRadius: "50%", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 30, color: "#fff", margin: "0 auto 20px" },
  successTitle: { fontSize: 22, fontWeight: 800, color: "#111827", margin: "0 0 10px", textAlign: "center" },
  successSub: { fontSize: 13, color: "#6B7280", textAlign: "center", lineHeight: 1.7, margin: "0 0 24px" },
  scoreBox: { background: "#F5F0FF", borderRadius: 16, padding: "20px", textAlign: "center", marginBottom: 12 },
  scoreNum: { fontSize: 48, fontWeight: 800, color: "#7B4FD4", lineHeight: 1 },
  scoreOf: { fontSize: 20, color: "#9CA3AF", fontWeight: 500 },
  scoreLabel: { fontSize: 12, color: "#6B7280", margin: "6px 0 0", fontWeight: 600 },
  countNote: { textAlign: "center", fontSize: 12, color: "#9CA3AF", margin: "0 0 20px" },
  resetBtn: { width: "100%", background: "#F3F4F6", color: "#374151", border: "none",
    borderRadius: 12, padding: "14px", fontSize: 14, fontWeight: 600, cursor: "pointer", display: "block" },
};

const ap = {
  overlay: { position: "fixed", inset: 0, background: "rgba(0,0,0,0.45)", zIndex: 999,
    display: "flex", alignItems: "center", justifyContent: "center", padding: 16 },
  panel: { background: "#fff", borderRadius: 20, padding: 24, width: "100%", maxWidth: 480,
    maxHeight: "85vh", overflowY: "auto", boxShadow: "0 8px 40px rgba(0,0,0,0.18)" },
  header: { display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 },
  title: { fontSize: 16, fontWeight: 800, color: "#111827" },
  closeBtn: { background: "none", border: "none", fontSize: 18, cursor: "pointer", color: "#6B7280" },
  statRow: { display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 10, marginBottom: 20 },
  statBox: { background: "#F9FAFB", borderRadius: 12, padding: "12px 8px", textAlign: "center", display: "flex", flexDirection: "column", gap: 4 },
  statNum: { fontSize: 24, fontWeight: 800, color: "#1E3A8A" },
  statLabel: { fontSize: 11, color: "#6B7280", fontWeight: 600 },
  listWrap: { display: "flex", flexDirection: "column", gap: 6, marginBottom: 20, maxHeight: 240, overflowY: "auto" },
  row: { display: "flex", alignItems: "center", gap: 8, background: "#F9FAFB", borderRadius: 10, padding: "10px 12px" },
  rowIdx: { fontSize: 11, color: "#9CA3AF", minWidth: 18 },
  rowName: { fontSize: 13, color: "#374151", fontWeight: 500, flex: 1 },
  rowScore: { fontSize: 13, color: "#7B4FD4", fontWeight: 700 },
  rowDate: { fontSize: 11, color: "#9CA3AF" },
  empty: { textAlign: "center", color: "#9CA3AF", fontSize: 13, margin: "20px 0" },
  btnRow: { display: "flex", gap: 10 },
  dlBtn: { flex: 1, background: "linear-gradient(135deg,#1E3A8A,#7B4FD4)", color: "#fff",
    border: "none", borderRadius: 12, padding: "13px", fontSize: 14, fontWeight: 700, cursor: "pointer" },
  clearBtn: { background: "#FEF2F2", color: "#EF4444", border: "none",
    borderRadius: 12, padding: "13px 16px", fontSize: 13, fontWeight: 600, cursor: "pointer" },
};

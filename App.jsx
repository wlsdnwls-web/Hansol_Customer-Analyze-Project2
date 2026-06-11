import { useState } from 'react';
import * as XLSX from 'xlsx';
import OpenAI from 'openai';
import './App.css';

const COUNTRY_FLAGS = {
  '일본': '🇯🇵', '미국': '🇺🇸', '독일': '🇩🇪', '베트남': '🇻🇳', '인도': '🇮🇳'
};

export default function App() {
  const [step, setStep] = useState(1);
  const [customers, setCustomers] = useState([]);
  const [countries, setCountries] = useState([]);
  const [selectedCountry, setSelectedCountry] = useState('');
  const [selectedCustomer, setSelectedCustomer] = useState(null);
  const [form, setForm] = useState({});
  const [result, setResult] = useState(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');

  function handleFileUpload(e) {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      const wb = XLSX.read(evt.target.result, { type: 'binary' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const data = XLSX.utils.sheet_to_json(ws);
      setCustomers(data);
      const uniqueCountries = [...new Set(data.map(r => r['국가']))];
      setCountries(uniqueCountries);
      setSelectedCountry('');
      setSelectedCustomer(null);
    };
    reader.readAsBinaryString(file);
  }

  function handleCountrySelect(country) {
    setSelectedCountry(country);
    setSelectedCustomer(null);
  }

  function handleCustomerSelect(c) {
    setSelectedCustomer(c);
  }

  function goToStep2() {
    if (!selectedCustomer) return;
    setForm({
      companyName: selectedCustomer['회사명'] || '',
      country: selectedCustomer['국가'] || '',
      industry: selectedCustomer['업종'] || '',
      contactName: selectedCustomer['담당자명'] || '',
      email: selectedCustomer['이메일'] || '',
      annualVolume: selectedCustomer['연간구매량'] || '',
      mainProducts: selectedCustomer['주요제품'] || '',
      meetingPurpose: '신규 전사지 공급 상담',
      ourStrength: '고발색, 빠른 전사 속도, 친환경 소재',
    });
    setResult(null);
    setError('');
    setStep(2);
  }

  function handleFormChange(key, value) {
    setForm(prev => ({ ...prev, [key]: value }));
  }

  async function runAnalysis() {
    const apiKey = import.meta.env.VITE_OPENAI_API_KEY;
    if (!apiKey) {
      setError('API 키가 설정되지 않았습니다. Vercel 환경변수 VITE_OPENAI_API_KEY를 확인해주세요.');
      return;
    }
    setLoading(true);
    setError('');
    try {
      const client = new OpenAI({ apiKey, dangerouslyAllowBrowser: true });
      const prompt = buildPrompt(form);
      const response = await client.chat.completions.create({
        model: 'gpt-4o',
        messages: [{ role: 'user', content: prompt }],
        temperature: 0.7,
      });
      const raw = response.choices[0].message.content;
      setResult(parseResult(raw));
      setStep(3);
    } catch (err) {
      setError('API 오류: ' + (err.message || String(err)));
    } finally {
      setLoading(false);
    }
  }

  function reset() {
    setStep(1);
    setSelectedCustomer(null);
    setSelectedCountry('');
    setResult(null);
    setError('');
  }

  const filteredCustomers = customers.filter(c => c['국가'] === selectedCountry);

  return (
    <div style={S.app}>
      <header style={S.header}>
        <div style={S.headerInner}>
          <span style={S.logo}>🖨️ SubliSales</span>
          <span style={S.subtitle}>전사지 해외영업 바이어 리서치</span>
          <StepIndicator current={step} />
        </div>
      </header>

      <main style={S.main}>
        {step === 1 && (
          <Step1
            customers={customers}
            countries={countries}
            selectedCountry={selectedCountry}
            selectedCustomer={selectedCustomer}
            filteredCustomers={filteredCustomers}
            onUpload={handleFileUpload}
            onCountrySelect={handleCountrySelect}
            onCustomerSelect={handleCustomerSelect}
            onNext={goToStep2}
          />
        )}
        {step === 2 && (
          <Step2
            form={form}
            onChange={handleFormChange}
            onAnalyze={runAnalysis}
            onBack={() => setStep(1)}
            loading={loading}
            error={error}
          />
        )}
        {step === 3 && result && (
          <Step3
            result={result}
            company={form.companyName}
            country={form.country}
            onReset={reset}
            onBack={() => setStep(2)}
          />
        )}
      </main>
    </div>
  );
}

function StepIndicator({ current }) {
  const steps = ['업로드 & 선택', '정보 확인', 'AI 분석'];
  return (
    <div style={S.stepBar}>
      {steps.map((label, i) => {
        const num = i + 1;
        const active = num === current;
        const done = num < current;
        return (
          <div key={num} style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
            <div style={{ ...S.stepCircle, ...(done ? S.stepDone : active ? S.stepActive : {}) }}>
              {done ? '✓' : num}
            </div>
            <span style={{ ...S.stepLabel, ...(active ? { color: '#fff', fontWeight: 700 } : {}) }}>{label}</span>
            {i < 2 && <div style={{ ...S.stepLine, ...(done ? S.stepLineDone : {}) }} />}
          </div>
        );
      })}
    </div>
  );
}

function Step1({ customers, countries, selectedCountry, selectedCustomer, filteredCustomers, onUpload, onCountrySelect, onCustomerSelect, onNext }) {
  return (
    <div style={S.card}>
      <h2 style={S.cardTitle}>📂 1단계: 고객사 선택</h2>

      <div style={S.section}>
        <h3 style={S.sectionTitle}>엑셀 파일 업로드</h3>
        <label style={{ display: 'flex', alignItems: 'center', gap: 12, cursor: 'pointer' }}>
          <input type="file" accept=".xlsx,.xls" onChange={onUpload} style={{ display: 'none' }} />
          <span style={S.fileBtn}>📎 파일 선택</span>
          <span style={{ color: '#94a3b8', fontSize: 13 }}>더미파일: dummy_customers.xlsx</span>
        </label>
        {customers.length > 0 && (
          <p style={{ color: '#10b981', fontWeight: 600, fontSize: 14, marginTop: 10 }}>
            ✅ {customers.length}개 고객사 로드 완료
          </p>
        )}
      </div>

      {countries.length > 0 && (
        <div style={S.section}>
          <h3 style={S.sectionTitle}>국가 선택</h3>
          <div style={{ display: 'flex', gap: 10, flexWrap: 'wrap' }}>
            {countries.map(c => (
              <button
                key={c}
                onClick={() => onCountrySelect(c)}
                style={{ ...S.countryBtn, ...(selectedCountry === c ? S.countryBtnActive : {}) }}
              >
                {COUNTRY_FLAGS[c] || '🌐'} {c}
              </button>
            ))}
          </div>
        </div>
      )}

      {selectedCountry && filteredCustomers.length > 0 && (
        <div style={S.section}>
          <h3 style={S.sectionTitle}>{selectedCountry} 고객사 ({filteredCustomers.length}개사)</h3>
          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(220px, 1fr))', gap: 12 }}>
            {filteredCustomers.map((c, i) => (
              <div
                key={i}
                onClick={() => onCustomerSelect(c)}
                style={{ ...S.customerCard, ...(selectedCustomer?.['회사명'] === c['회사명'] ? S.customerCardActive : {}) }}
              >
                <div style={{ fontWeight: 700, fontSize: 14, color: '#1e293b', marginBottom: 4 }}>{c['회사명']}</div>
                <div style={{ fontSize: 12, color: '#64748b', marginBottom: 2 }}>{c['업종']} · {c['담당자명']}</div>
                <div style={{ fontSize: 12, color: '#4f46e5', fontWeight: 600 }}>연간 {c['연간구매량']}장</div>
              </div>
            ))}
          </div>
        </div>
      )}

      {selectedCustomer && (
        <div style={{ background: '#eef2ff', border: '1px solid #c7d2fe', borderRadius: 8, padding: '10px 16px', color: '#4338ca', fontSize: 14, marginBottom: 20 }}>
          선택됨: <strong>{selectedCustomer['회사명']}</strong> ({selectedCustomer['국가']})
        </div>
      )}

      <button
        onClick={onNext}
        disabled={!selectedCustomer}
        style={{ ...S.btnPrimary, ...(selectedCustomer ? {} : S.btnDisabled) }}
      >
        다음 단계 →
      </button>
    </div>
  );
}

function Step2({ form, onChange, onAnalyze, onBack, loading, error }) {
  const fields = [
    { key: 'companyName', label: '회사명', icon: '🏢' },
    { key: 'country', label: '국가', icon: '🌍' },
    { key: 'industry', label: '업종', icon: '🏭' },
    { key: 'contactName', label: '담당자명', icon: '👤' },
    { key: 'email', label: '이메일', icon: '📧' },
    { key: 'annualVolume', label: '연간구매량 (장)', icon: '📦' },
    { key: 'mainProducts', label: '주요 구매 제품', icon: '🖨️' },
    { key: 'meetingPurpose', label: '미팅 목적', icon: '🎯' },
    { key: 'ourStrength', label: '우리 제품 강점', icon: '⭐' },
  ];

  return (
    <div style={S.card}>
      <h2 style={S.cardTitle}>📋 2단계: 바이어 정보 확인</h2>
      <p style={{ color: '#64748b', fontSize: 14, marginBottom: 24 }}>자동 입력된 정보를 확인하고 필요시 수정하세요.</p>

      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px 24px', marginBottom: 24 }}>
        {fields.map(({ key, label, icon }) => (
          <div key={key} style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
            <label style={{ fontSize: 13, fontWeight: 600, color: '#475569' }}>{icon} {label}</label>
            <input
              value={form[key] || ''}
              onChange={e => onChange(key, e.target.value)}
              style={S.input}
            />
          </div>
        ))}
      </div>

      {error && (
        <div style={{ background: '#fef2f2', border: '1px solid #fecaca', borderRadius: 8, padding: '12px 16px', color: '#dc2626', fontSize: 14, marginBottom: 16 }}>
          {error}
        </div>
      )}

      <div style={S.btnRow}>
        <button onClick={onBack} style={S.btnSecondary}>← 이전</button>
        <button onClick={onAnalyze} disabled={loading} style={{ ...S.btnPrimary, minWidth: 180 }}>
          {loading ? '⏳ 분석 중...' : '🤖 AI 분석 시작'}
        </button>
      </div>
    </div>
  );
}

function Step3({ result, company, country, onReset, onBack }) {
  const sections = [
    { key: 'marketTrend', icon: '📈', title: '시장 트렌드', bg: '#eff6ff', bd: '#bfdbfe' },
    { key: 'expectedNeeds', icon: '💡', title: '예상 니즈', bg: '#f0fdf4', bd: '#bbf7d0' },
    { key: 'salesStrategy', icon: '🎯', title: '영업 전략', bg: '#fdf4ff', bd: '#e9d5ff' },
    { key: 'qna', icon: '💬', title: '예상 Q&A', bg: '#fff7ed', bd: '#fed7aa' },
  ];

  return (
    <div style={S.card}>
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginBottom: 24, flexWrap: 'wrap', gap: 12 }}>
        <h2 style={S.cardTitle}>🤖 3단계: AI 분석 결과</h2>
        <div style={{ background: '#eef2ff', border: '1px solid #c7d2fe', borderRadius: 20, padding: '6px 14px', fontSize: 14, color: '#4338ca' }}>
          {COUNTRY_FLAGS[country] || '🌐'} {country} · <strong>{company}</strong>
        </div>
      </div>

      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 16, marginBottom: 24 }}>
        {sections.map(({ key, icon, title, bg, bd }) => {
          const lines = (result[key] || '').split('\n').filter(Boolean);
          return (
            <div key={key} style={{ border: `1.5px solid ${bd}`, borderRadius: 12, padding: '18px 20px', background: bg }}>
              <h3 style={{ fontSize: 15, fontWeight: 700, color: '#1e293b', marginBottom: 12, marginTop: 0 }}>{icon} {title}</h3>
              <ul style={{ listStyle: 'none', padding: 0, margin: 0, display: 'flex', flexDirection: 'column', gap: 8 }}>
                {lines.map((line, i) => (
                  <li key={i} style={{ fontSize: 13.5, color: '#334155', lineHeight: 1.6 }}>
                    • {line.replace(/^[-•*]\s*/, '')}
                  </li>
                ))}
              </ul>
            </div>
          );
        })}
      </div>

      <div style={S.btnRow}>
        <button onClick={onBack} style={S.btnSecondary}>← 다시 분석</button>
        <button onClick={onReset} style={S.btnPrimary}>🔄 새 고객사 분석</button>
      </div>
    </div>
  );
}

function buildPrompt(form) {
  return `당신은 전사지(dye sublimation paper) 전문 해외영업 컨설턴트입니다.
아래 바이어 정보를 기반으로 영업 미팅 준비를 위한 상세 분석을 제공해주세요.

[바이어 정보]
- 회사명: ${form.companyName}
- 국가: ${form.country}
- 업종: ${form.industry}
- 담당자: ${form.contactName}
- 연간구매량: ${form.annualVolume}장
- 주요 구매 제품: ${form.mainProducts}
- 미팅 목적: ${form.meetingPurpose}
- 우리 제품 강점: ${form.ourStrength}

다음 4가지 항목을 각각 구체적으로 분석하세요. 각 항목은 불릿포인트 3~5개로 작성하세요.

[시장트렌드]
${form.country} 전사지 시장의 최근 트렌드와 성장 동력을 분석하세요.

[예상니즈]
${form.companyName}(${form.industry})이 전사지 공급사에게 기대하는 핵심 니즈를 예측하세요.

[영업전략]
이 바이어에게 효과적인 맞춤형 영업 전략과 접근법을 제안하세요.

[예상Q&A]
바이어가 미팅에서 질문할 가능성이 높은 질문 3~4개와 모범 답변을 작성하세요.

응답 형식:
[시장트렌드]
- (내용)

[예상니즈]
- (내용)

[영업전략]
- (내용)

[예상Q&A]
- Q: (질문) / A: (답변)`;
}

function parseResult(raw) {
  const extract = (tag) => {
    const regex = new RegExp(`\\[${tag}\\]([\\s\\S]*?)(?=\\[|$)`);
    const match = raw.match(regex);
    return match ? match[1].trim() : '';
  };
  return {
    marketTrend: extract('시장트렌드'),
    expectedNeeds: extract('예상니즈'),
    salesStrategy: extract('영업전략'),
    qna: extract('예상Q&A'),
  };
}

const S = {
  app: { minHeight: '100vh', background: '#f1f5f9', fontFamily: "'Segoe UI', 'Malgun Gothic', sans-serif" },
  header: { background: 'linear-gradient(135deg, #4f46e5 0%, #7c3aed 100%)', padding: '16px 24px', boxShadow: '0 2px 8px rgba(0,0,0,0.15)' },
  headerInner: { maxWidth: 960, margin: '0 auto', display: 'flex', alignItems: 'center', gap: 16, flexWrap: 'wrap' },
  logo: { color: '#fff', fontSize: 22, fontWeight: 800 },
  subtitle: { color: '#c7d2fe', fontSize: 13 },
  stepBar: { marginLeft: 'auto', display: 'flex', alignItems: 'center', gap: 4 },
  stepCircle: { width: 26, height: 26, borderRadius: '50%', background: 'rgba(255,255,255,0.2)', color: '#c7d2fe', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: 12, fontWeight: 700 },
  stepActive: { background: '#fff', color: '#4f46e5' },
  stepDone: { background: '#10b981', color: '#fff' },
  stepLabel: { color: '#a5b4fc', fontSize: 11, whiteSpace: 'nowrap' },
  stepLine: { width: 20, height: 2, background: 'rgba(255,255,255,0.2)', marginLeft: 4 },
  stepLineDone: { background: '#10b981' },
  main: { maxWidth: 960, margin: '32px auto', padding: '0 16px 48px' },
  card: { background: '#fff', borderRadius: 16, padding: 32, boxShadow: '0 4px 24px rgba(0,0,0,0.08)' },
  cardTitle: { fontSize: 22, fontWeight: 700, color: '#1e293b', marginBottom: 8, marginTop: 0 },
  section: { marginBottom: 28 },
  sectionTitle: { fontSize: 13, fontWeight: 600, color: '#64748b', textTransform: 'uppercase', letterSpacing: 0.5, marginBottom: 12 },
  fileBtn: { background: '#4f46e5', color: '#fff', padding: '8px 16px', borderRadius: 8, fontSize: 14, fontWeight: 600, cursor: 'pointer' },
  countryBtn: { padding: '10px 20px', borderRadius: 10, border: '2px solid #e2e8f0', background: '#f8fafc', fontSize: 15, cursor: 'pointer', fontWeight: 600 },
  countryBtnActive: { borderColor: '#4f46e5', background: '#eef2ff', color: '#4f46e5' },
  customerCard: { border: '2px solid #e2e8f0', borderRadius: 10, padding: '14px 16px', cursor: 'pointer', background: '#f8fafc' },
  customerCardActive: { borderColor: '#4f46e5', background: '#eef2ff', boxShadow: '0 0 0 3px #c7d2fe' },
  input: { padding: '10px 12px', border: '1.5px solid #e2e8f0', borderRadius: 8, fontSize: 14, outline: 'none', color: '#1e293b', fontFamily: 'inherit' },
  btnRow: { display: 'flex', gap: 12, justifyContent: 'flex-end', marginTop: 24 },
  btnPrimary: { background: 'linear-gradient(135deg, #4f46e5, #7c3aed)', color: '#fff', border: 'none', borderRadius: 10, padding: '12px 28px', fontSize: 15, fontWeight: 700, cursor: 'pointer' },
  btnSecondary: { background: '#f1f5f9', color: '#475569', border: '1.5px solid #e2e8f0', borderRadius: 10, padding: '12px 24px', fontSize: 14, fontWeight: 600, cursor: 'pointer' },
  btnDisabled: { opacity: 0.4, cursor: 'not-allowed' },
};

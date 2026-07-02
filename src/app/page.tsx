"use client";

import dynamic from "next/dynamic";
import { useEffect, useState } from "react";

const BankApp = dynamic(() => import("@/original/App"), {
  ssr: false,
});

type Screen = "welcome" | "select" | "bank" | "tashilat";

export default function Page() {
  const [screen, setScreen] = useState<Screen>("welcome");
  const [fadeIn, setFadeIn] = useState(false);

  useEffect(() => {
    setFadeIn(true);
    if (screen === "welcome") {
      const t = setTimeout(() => {
        setFadeIn(false);
        setTimeout(() => {
          setScreen("select");
          setFadeIn(true);
        }, 400);
      }, 2200);
      return () => clearTimeout(t);
    }
  }, [screen]);

  if (screen === "bank") {
    return <BankApp />;
  }

  if (screen === "tashilat") {
    return <TashilatPlaceholder onBack={() => setScreen("select")} />;
  }

  if (screen === "welcome") {
    return <WelcomeScreen fadeIn={fadeIn} />;
  }

  return <SelectScreen fadeIn={fadeIn} onSelect={(s) => setScreen(s)} />;
}

// ─────────────────────────────────────────────────────────────────────────
// Welcome Splash Screen
// ─────────────────────────────────────────────────────────────────────────
function WelcomeScreen({ fadeIn }: { fadeIn: boolean }) {
  return (
    <div
      style={{
        minHeight: "100vh",
        display: "flex",
        alignItems: "center",
        justifyContent: "center",
        background:
          "radial-gradient(ellipse at top, #15315e 0%, #0a1628 60%, #050b18 100%)",
        position: "relative",
        overflow: "hidden",
      }}
    >
      {/* Decorative shapes */}
      <div
        style={{
          position: "absolute",
          width: 480,
          height: 480,
          borderRadius: "50%",
          background:
            "radial-gradient(circle, rgba(201,168,76,.18), transparent 70%)",
          top: -120,
          right: -120,
          filter: "blur(40px)",
        }}
      />
      <div
        style={{
          position: "absolute",
          width: 420,
          height: 420,
          borderRadius: "50%",
          background:
            "radial-gradient(circle, rgba(96,165,250,.15), transparent 70%)",
          bottom: -120,
          left: -120,
          filter: "blur(40px)",
        }}
      />

      <div
        style={{
          textAlign: "center",
          opacity: fadeIn ? 1 : 0,
          transform: fadeIn ? "translateY(0)" : "translateY(20px)",
          transition: "all .8s cubic-bezier(.2,.7,.3,1)",
          zIndex: 1,
        }}
      >
        <div
          style={{
            width: 130,
            height: 130,
            borderRadius: "50%",
            background:
              "linear-gradient(145deg,#c9a84c 0%,#a07830 60%,#7a5a22 100%)",
            display: "flex",
            alignItems: "center",
            justifyContent: "center",
            margin: "0 auto 28px",
            fontSize: 64,
            boxShadow:
              "0 20px 60px rgba(201,168,76,.4), inset 0 -6px 18px rgba(0,0,0,.3)",
            animation: "pulse 2s ease-in-out infinite",
          }}
        >
          🏦
        </div>
        <h1
          style={{
            color: "#f0d98a",
            fontSize: 38,
            fontWeight: 800,
            letterSpacing: 1,
            marginBottom: 12,
            textShadow: "0 4px 20px rgba(201,168,76,.3)",
          }}
        >
          خوش آمدید
        </h1>
        <p
          style={{
            color: "#9bb5d4",
            fontSize: 17,
            fontWeight: 600,
          }}
        >
          سامانه مدیریت خدمات بانکی
        </p>

        <div
          style={{
            marginTop: 40,
            display: "flex",
            gap: 8,
            justifyContent: "center",
          }}
        >
          <Dot delay={0} />
          <Dot delay={0.2} />
          <Dot delay={0.4} />
        </div>
      </div>

      <style>{`
        @keyframes pulse {
          0%, 100% { transform: scale(1); }
          50% { transform: scale(1.05); }
        }
        @keyframes bounce {
          0%, 80%, 100% { transform: scale(0.7); opacity: .4; }
          40% { transform: scale(1); opacity: 1; }
        }
      `}</style>
    </div>
  );
}

function Dot({ delay }: { delay: number }) {
  return (
    <span
      style={{
        width: 10,
        height: 10,
        borderRadius: "50%",
        background: "#c9a84c",
        display: "inline-block",
        animation: `bounce 1.4s ease-in-out ${delay}s infinite`,
      }}
    />
  );
}

// ─────────────────────────────────────────────────────────────────────────
// Selection Screen — Sandogh vs Tashilat
// ─────────────────────────────────────────────────────────────────────────
function SelectScreen({
  fadeIn,
  onSelect,
}: {
  fadeIn: boolean;
  onSelect: (s: Screen) => void;
}) {
  return (
    <div
      style={{
        minHeight: "100vh",
        display: "flex",
        flexDirection: "column",
        alignItems: "center",
        justifyContent: "center",
        padding: "40px 20px",
        background:
          "radial-gradient(ellipse at top, #15315e 0%, #0a1628 60%, #050b18 100%)",
        position: "relative",
        overflow: "hidden",
      }}
    >
      <div
        style={{
          position: "absolute",
          width: 480,
          height: 480,
          borderRadius: "50%",
          background:
            "radial-gradient(circle, rgba(201,168,76,.12), transparent 70%)",
          top: -140,
          right: -140,
          filter: "blur(50px)",
        }}
      />
      <div
        style={{
          position: "absolute",
          width: 420,
          height: 420,
          borderRadius: "50%",
          background:
            "radial-gradient(circle, rgba(96,165,250,.12), transparent 70%)",
          bottom: -140,
          left: -140,
          filter: "blur(50px)",
        }}
      />

      <div
        style={{
          textAlign: "center",
          marginBottom: 50,
          opacity: fadeIn ? 1 : 0,
          transform: fadeIn ? "translateY(0)" : "translateY(-15px)",
          transition: "all .7s cubic-bezier(.2,.7,.3,1)",
          zIndex: 1,
        }}
      >
        <h1
          style={{
            color: "#f0d98a",
            fontSize: 32,
            fontWeight: 800,
            marginBottom: 10,
            textShadow: "0 4px 20px rgba(201,168,76,.3)",
          }}
        >
          لطفاً بخش مورد نظر را انتخاب کنید
        </h1>
        <p style={{ color: "#9bb5d4", fontSize: 15 }}>
          برای ورود به هر بخش روی کارت مربوطه کلیک کنید
        </p>
      </div>

      <div
        style={{
          display: "grid",
          gridTemplateColumns: "repeat(auto-fit, minmax(280px, 1fr))",
          gap: 28,
          maxWidth: 800,
          width: "100%",
          opacity: fadeIn ? 1 : 0,
          transform: fadeIn ? "translateY(0)" : "translateY(20px)",
          transition: "all .9s cubic-bezier(.2,.7,.3,1) .15s",
          zIndex: 1,
        }}
      >
        <BigCard
          icon="💰"
          title="صندوق"
          subtitle="مدیریت وجوه، چک، سفته و اسناد بانکی"
          gradient="linear-gradient(145deg, rgba(201,168,76,.18), rgba(160,120,48,.08))"
          borderColor="rgba(201,168,76,.4)"
          glowColor="rgba(201,168,76,.35)"
          onClick={() => onSelect("bank")}
        />
        <BigCard
          icon="📊"
          title="تسهیلات"
          subtitle="مدیریت وام‌ها و تسهیلات اعطایی"
          gradient="linear-gradient(145deg, rgba(96,165,250,.18), rgba(37,99,235,.08))"
          borderColor="rgba(96,165,250,.4)"
          glowColor="rgba(96,165,250,.35)"
          onClick={() => onSelect("tashilat")}
        />
      </div>

      <div
        style={{
          marginTop: 26,
          display: "flex",
          justifyContent: "center",
          opacity: fadeIn ? 1 : 0,
          transform: fadeIn ? "translateY(0)" : "translateY(20px)",
          transition: "all 1s cubic-bezier(.2,.7,.3,1) .25s",
          zIndex: 1,
        }}
      >
        <a
          href="/bank-offline.html"
          download="bank-offline.html"
          style={{
            display: "inline-flex",
            alignItems: "center",
            gap: 10,
            padding: "12px 22px",
            borderRadius: 14,
            background: "rgba(255,255,255,.06)",
            border: "1px solid rgba(255,255,255,.14)",
            color: "#dbe5f0",
            textDecoration: "none",
            fontFamily: "'Vazirmatn',Tahoma,sans-serif",
            fontSize: 13,
            fontWeight: 700,
            boxShadow: "0 8px 24px rgba(0,0,0,.25)",
          }}
        >
          <span>📦</span>
          دانلود نسخه آفلاین HTML
        </a>
      </div>
    </div>
  );
}

function BigCard({
  icon,
  title,
  subtitle,
  gradient,
  borderColor,
  glowColor,
  onClick,
}: {
  icon: string;
  title: string;
  subtitle: string;
  gradient: string;
  borderColor: string;
  glowColor: string;
  onClick: () => void;
}) {
  return (
    <button
      onClick={onClick}
      style={{
        background: gradient,
        border: `2px solid ${borderColor}`,
        borderRadius: 24,
        padding: "44px 28px",
        cursor: "pointer",
        transition: "all .35s cubic-bezier(.2,.7,.3,1)",
        display: "flex",
        flexDirection: "column",
        alignItems: "center",
        gap: 18,
        fontFamily: "'Vazirmatn',Tahoma,sans-serif",
        backdropFilter: "blur(10px)",
        boxShadow: "0 8px 28px rgba(0,0,0,.35)",
      }}
      onMouseEnter={(e) => {
        const t = e.currentTarget as HTMLElement;
        t.style.transform = "translateY(-8px) scale(1.02)";
        t.style.boxShadow = `0 22px 50px ${glowColor}, 0 8px 28px rgba(0,0,0,.45)`;
        t.style.borderColor = borderColor.replace(".4)", ".8)");
      }}
      onMouseLeave={(e) => {
        const t = e.currentTarget as HTMLElement;
        t.style.transform = "translateY(0) scale(1)";
        t.style.boxShadow = "0 8px 28px rgba(0,0,0,.35)";
        t.style.borderColor = borderColor;
      }}
    >
      <div
        style={{
          width: 96,
          height: 96,
          borderRadius: "50%",
          background:
            "linear-gradient(145deg, rgba(255,255,255,.08), rgba(0,0,0,.15))",
          display: "flex",
          alignItems: "center",
          justifyContent: "center",
          fontSize: 52,
          boxShadow: `inset 0 -4px 12px rgba(0,0,0,.3), 0 6px 20px ${glowColor}`,
        }}
      >
        {icon}
      </div>
      <div
        style={{
          color: "#f0d98a",
          fontSize: 26,
          fontWeight: 800,
          letterSpacing: 0.5,
        }}
      >
        {title}
      </div>
      <div
        style={{
          color: "#9bb5d4",
          fontSize: 13,
          fontWeight: 600,
          lineHeight: 1.7,
          maxWidth: 240,
        }}
      >
        {subtitle}
      </div>
      <div
        style={{
          marginTop: 8,
          padding: "8px 22px",
          borderRadius: 999,
          background: "rgba(255,255,255,.06)",
          border: "1px solid rgba(255,255,255,.1)",
          color: "#e8d5a3",
          fontSize: 12,
          fontWeight: 700,
        }}
      >
        ورود →
      </div>
    </button>
  );
}

// ─────────────────────────────────────────────────────────────────────────
// Tashilat (Loans) Placeholder
// ─────────────────────────────────────────────────────────────────────────
function TashilatPlaceholder({ onBack }: { onBack: () => void }) {
  return (
    <div
      style={{
        minHeight: "100vh",
        display: "flex",
        flexDirection: "column",
        alignItems: "center",
        justifyContent: "center",
        padding: "40px 20px",
        background:
          "radial-gradient(ellipse at top, #15315e 0%, #0a1628 60%, #050b18 100%)",
        textAlign: "center",
      }}
    >
      <div
        style={{
          width: 110,
          height: 110,
          borderRadius: "50%",
          background:
            "linear-gradient(145deg, rgba(96,165,250,.25), rgba(37,99,235,.1))",
          display: "flex",
          alignItems: "center",
          justifyContent: "center",
          fontSize: 56,
          marginBottom: 24,
          border: "2px solid rgba(96,165,250,.4)",
          boxShadow: "0 12px 40px rgba(96,165,250,.3)",
        }}
      >
        📊
      </div>
      <h1
        style={{
          color: "#f0d98a",
          fontSize: 32,
          fontWeight: 800,
          marginBottom: 12,
        }}
      >
        بخش تسهیلات
      </h1>
      <p
        style={{
          color: "#9bb5d4",
          fontSize: 16,
          marginBottom: 8,
          maxWidth: 460,
          lineHeight: 1.8,
        }}
      >
        این بخش در حال آماده‌سازی است.
      </p>
      <p style={{ color: "#5a7a9a", fontSize: 13, marginBottom: 32 }}>
        قابلیت‌های این صفحه بر اساس نیاز شما در ادامه اضافه می‌شود.
      </p>
      <button
        onClick={onBack}
        style={{
          padding: "12px 28px",
          borderRadius: 12,
          border: "1px solid rgba(201,168,76,.35)",
          background:
            "linear-gradient(135deg, rgba(201,168,76,.18), rgba(160,120,48,.08))",
          color: "#f0d98a",
          fontSize: 14,
          fontWeight: 700,
          cursor: "pointer",
          fontFamily: "'Vazirmatn',Tahoma,sans-serif",
          transition: "all .25s",
        }}
        onMouseEnter={(e) => {
          (e.currentTarget as HTMLElement).style.transform = "translateY(-2px)";
          (e.currentTarget as HTMLElement).style.boxShadow =
            "0 8px 24px rgba(201,168,76,.3)";
        }}
        onMouseLeave={(e) => {
          (e.currentTarget as HTMLElement).style.transform = "translateY(0)";
          (e.currentTarget as HTMLElement).style.boxShadow = "none";
        }}
      >
        ← بازگشت به انتخاب
      </button>
    </div>
  );
}

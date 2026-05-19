"use client";
import { useState } from "react";
import { useRouter } from "next/navigation";

export default function LoginPage() {
  const [password, setPassword] = useState("");
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);
  const router = useRouter();

  const handleSubmit = async (e) => {
    e.preventDefault();
    setLoading(true);
    setError("");

    try {
      const res = await fetch("/api/auth", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ password }),
      });
      const data = await res.json();
      if (data.success) {
        router.push("/");
      } else {
        setError("Wrong password");
      }
    } catch {
      setError("Connection error");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div style={styles.container}>
      <div style={styles.card}>
        <div style={styles.logo}>PB</div>
        <h1 style={styles.title}>Persona Bot</h1>
        <p style={styles.sub}>Enter password to continue</p>
        <div style={styles.formWrap}>
          <input
            type="password"
            value={password}
            onChange={(e) => setPassword(e.target.value)}
            onKeyDown={(e) => e.key === "Enter" && handleSubmit(e)}
            placeholder="Password"
            style={styles.input}
            autoFocus
          />
          <button
            onClick={handleSubmit}
            disabled={loading || !password}
            style={{ ...styles.btn, opacity: loading || !password ? 0.5 : 1 }}
          >
            {loading ? "..." : "Enter"}
          </button>
        </div>
        {error && <p style={styles.error}>{error}</p>}
      </div>
    </div>
  );
}

const styles = {
  container: {
    minHeight: "100vh",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    padding: 24,
  },
  card: {
    textAlign: "center",
    maxWidth: 360,
    width: "100%",
    animation: "fadeUp 0.5s ease",
  },
  logo: {
    display: "inline-flex",
    alignItems: "center",
    justifyContent: "center",
    width: 56,
    height: 56,
    borderRadius: 14,
    background: "#1a1a1a",
    color: "#faf9f7",
    fontSize: 20,
    fontWeight: 700,
    letterSpacing: 1,
    marginBottom: 20,
  },
  title: {
    fontSize: 28,
    fontWeight: 700,
    marginBottom: 4,
    letterSpacing: "-0.5px",
  },
  sub: {
    fontSize: 14,
    color: "#6b7280",
    marginBottom: 28,
  },
  formWrap: {
    display: "flex",
    gap: 10,
  },
  input: {
    flex: 1,
    padding: "12px 16px",
    border: "1.5px solid #d4cfc7",
    borderRadius: 12,
    fontSize: 14,
    fontFamily: "'DM Sans', sans-serif",
    outline: "none",
    background: "#fff",
  },
  btn: {
    padding: "12px 24px",
    borderRadius: 12,
    border: "none",
    background: "#1a1a1a",
    color: "#fff",
    fontSize: 14,
    fontWeight: 600,
    cursor: "pointer",
    fontFamily: "'DM Sans', sans-serif",
    transition: "opacity 0.2s",
  },
  error: {
    marginTop: 12,
    fontSize: 13,
    color: "#dc2626",
  },
};

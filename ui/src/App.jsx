import { Routes, Route, useNavigate } from "react-router-dom";
import Comprobantes from "./pages/Comprobantes";

export default function App() {
  const navigate = useNavigate();

  return (
    <Routes>

      {/* INICIO */}
      <Route
        path="/"
        element={
          <div style={{
            minHeight: "100vh",
            background: "linear-gradient(135deg, #0f2027, #203a43, #2c5364)",
            color: "white",
            display: "flex",
            alignItems: "center",
            justifyContent: "center",
            fontFamily: "system-ui"
          }}>
            <div style={{
              background: "rgba(255,255,255,0.08)",
              padding: 40,
              borderRadius: 20,
              boxShadow: "0 20px 60px rgba(0,0,0,0.4)",
              maxWidth: 600,
              width: "100%",
              textAlign: "center"
            }}>
              <h1 style={{ fontSize: 36, marginBottom: 10 }}>
                🌱 Pimex Agro
              </h1>

              <p style={{ opacity: 0.85, marginBottom: 30 }}>
                Plataforma inteligente para control de comprobantes agro y IVA Digital
              </p>

              <div style={{ display: "grid", gap: 15 }}>
                <button
                  style={btnPrimary}
                  onClick={() => navigate("/comprobantes")}
                >
                  Subir comprobantes
                </button>

                <button style={btnSecondary}>
                  Procesar mes
                </button>

                <button style={btnOutline}>
                  Descargar CSV / TXT
                </button>
              </div>
            </div>
          </div>
        }
      />

      {/* COMPROBANTES */}
      <Route
        path="/comprobantes"
        element={<Comprobantes />}
      />

    </Routes>
  );
}

const btnPrimary = {
  padding: "14px 20px",
  borderRadius: 12,
  border: "none",
  background: "linear-gradient(135deg, #43cea2, #185a9d)",
  color: "white",
  fontSize: 16,
  fontWeight: 600,
  cursor: "pointer"
};

const btnSecondary = {
  padding: "14px 20px",
  borderRadius: 12,
  border: "none",
  background: "linear-gradient(135deg, #f7971e, #ffd200)",
  color: "#222",
  fontSize: 16,
  fontWeight: 600,
  cursor: "pointer"
};

const btnOutline = {
  padding: "14px 20px",
  borderRadius: 12,
  border: "2px solid rgba(255,255,255,0.4)",
  background: "transparent",
  color: "white",
  fontSize: 16,
  fontWeight: 600,
  cursor: "pointer"
};

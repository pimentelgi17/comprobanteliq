export default function Comprobantes() {
  return (
    <div style={{
      minHeight: "100vh",
      background: "#0f2027",
      color: "white",
      padding: 40,
      fontFamily: "system-ui"
    }}>
      <h1>📄 Comprobantes</h1>
      <p>Acá vas a subir y ver los PDFs procesados.</p>

      <button
        onClick={() => window.history.back()}
        style={{
          marginTop: 20,
          padding: "10px 16px",
          borderRadius: 10,
          border: "none",
          cursor: "pointer"
        }}
      >
        ← Volver
      </button>
    </div>
  )
}

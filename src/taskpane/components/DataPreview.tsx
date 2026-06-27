import * as React from "react";
import { Label } from "@fluentui/react-components";

interface DataPreviewProps {
    values: unknown;
}

const labelStyle: React.CSSProperties = { display: "block", marginBottom: "6px", fontWeight: "bold" };

const tableStyle: React.CSSProperties = {
    width: "100%",
    borderCollapse: "collapse",
    fontSize: "12px",
};

const thStyle: React.CSSProperties = {
    background: "#0078d4",
    color: "#fff",
    padding: "5px 8px",
    textAlign: "left",
    fontWeight: "600",
    border: "1px solid #005a9e",
    whiteSpace: "nowrap",
};

const tdStyle: React.CSSProperties = {
    padding: "4px 8px",
    border: "1px solid #ddd",
    whiteSpace: "nowrap",
};

const DataPreview: React.FC<DataPreviewProps> = ({ values }) => {
    if (!values) return null;

    const rows = values as string[][];
    if (!Array.isArray(rows) || rows.length === 0) return null;

    const headers = rows[0];
    const dataRows = rows.slice(1);

    return (
        <div style={{ marginTop: "16px" }}>
            <Label style={labelStyle}>Data Preview:</Label>
            <div style={{ overflowX: "auto", maxHeight: "180px", overflowY: "auto", border: "1px solid #ddd", borderRadius: "4px" }}>
                <table style={tableStyle}>
                    <thead>
                        <tr>
                            {headers.map((h, i) => (
                                <th key={i} style={thStyle}>{h !== null && h !== undefined ? String(h) : ""}</th>
                            ))}
                        </tr>
                    </thead>
                    <tbody>
                        {dataRows.map((row, ri) => (
                            <tr key={ri} style={{ background: ri % 2 === 0 ? "#fff" : "#f5f9ff" }}>
                                {row.map((cell, ci) => (
                                    <td key={ci} style={tdStyle}>{cell !== null && cell !== undefined ? String(cell) : ""}</td>
                                ))}
                            </tr>
                        ))}
                    </tbody>
                </table>
            </div>
        </div>
    );
};

export default DataPreview;
import * as React from "react";
import { Button, Spinner, Label } from "@fluentui/react-components";
import { LinkRecord } from "../linkService";

interface LinkedRangesListProps {
    links: LinkRecord[];
    updatingId: string | null;
    onRefreshLink: (link: LinkRecord) => void;
    onUpdateAll: () => void;
    onDeleteLink: (id: string) => void;
}

const labelStyle: React.CSSProperties = { display: "block", marginBottom: "4px", fontWeight: "bold" };
const linkItemStyle: React.CSSProperties = {
    padding: "8px",
    marginTop: "8px",
    border: "1px solid #ddd",
    borderRadius: "4px",
    fontSize: "12px",
};
const linkHeaderStyle: React.CSSProperties = {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "center",
};

const LinkedRangesList: React.FC<LinkedRangesListProps> = ({ links, updatingId, onRefreshLink, onUpdateAll, onDeleteLink }) => {
    if (links.length === 0) return null;

    return (
        <div style={{ marginTop: "16px" }}>
            <Label style={labelStyle}>Linked Ranges ({links.length}):</Label>
            {links.map(l => (
                <div key={l.id} style={linkItemStyle}>
                    <div style={linkHeaderStyle}>
                        <span style={{ display: "flex", alignItems: "center", gap: "6px" }}>
                            <span
                                title={l.status === "error" ? "Broken" : "Valid"}
                                style={{
                                    display: "inline-block",
                                    width: "8px",
                                    height: "8px",
                                    borderRadius: "50%",
                                    backgroundColor: l.status === "error" ? "#d13438" : "#107c10",
                                }}
                            />
                            <strong>{l.excelFileName}</strong>
                        </span>
                        {updatingId === l.id
                            ? <Spinner size="tiny" />
                            : <div style={{ display: "flex", gap: "4px" }}>
                                <Button size="small" onClick={() => onRefreshLink(l)}>Refresh</Button>
                                <Button size="small" appearance="subtle" onClick={() => onDeleteLink(l.id)}>Delete</Button>
                              </div>
                        }
                    </div>
                    <div style={{ marginTop: "4px", color: "#555" }}>
                        {l.linkType === "chart" 
                          ? <span>&#128202; Chart: {l.chartName} &rarr; Slide {l.slideIndex + 1}</span>
                          : <span>&#128196; Range: {l.sheet}!{l.range} &rarr; Slide {l.slideIndex + 1}</span>
                        }
                    </div>
                    {l.lastUpdated && (
                        <div style={{ fontSize: "11px", color: "#888" }}>Updated: {l.lastUpdated}</div>
                    )}
                    {l.errorMsg && (
                        <div style={{ fontSize: "11px", color: "#d13438" }}>{l.errorMsg}</div>
                    )}
                </div>
            ))}
            <Button appearance="primary" style={{ marginTop: "8px" }} onClick={onUpdateAll}>
                Update All Links
            </Button>
        </div>
    );
};

export default LinkedRangesList;

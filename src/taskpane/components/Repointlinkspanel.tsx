import * as React from "react";
import { Button, Dropdown, Option, Label, Spinner } from "@fluentui/react-components";

export interface LinkedFileOption {
    id: string;
    name: string;
}

export interface ExcelFile {
    id: string;
    name: string;
}

interface RePointLinksPanelProps {
    linkedFileOptions: LinkedFileOption[];
    allFiles: ExcelFile[];
    fromFileId: string;
    toFileId: string;
    toFileName: string;
    isRePointing: boolean;
    onFromFileChange: (id: string) => void;
    onToFileChange: (id: string, name: string) => void;
    onRePoint: () => void;
}

const labelStyle: React.CSSProperties = { display: "block", marginBottom: "4px", fontWeight: "bold" };

const RePointLinksPanel: React.FC<RePointLinksPanelProps> = ({
    linkedFileOptions,
    allFiles,
    fromFileId,
    toFileName,
    isRePointing,
    onFromFileChange,
    onToFileChange,
    onRePoint,
}) => {
    if (linkedFileOptions.length === 0 || allFiles.length === 0) return null;

    const fromFileName = linkedFileOptions.find(f => f.id === fromFileId)?.name || "";

    return (
        <div style={{ marginTop: "16px" }}>
            <Label style={labelStyle}>Re-point Links to a New File (Template Behaviour):</Label>
            <div style={{ fontSize: "11px", color: "#666", marginBottom: "8px" }}>
                Switch every link currently using the old file so it uses the new file instead.
                Useful when you duplicate this template for a new report period.
            </div>

            <Label style={labelStyle}>Old File (currently linked):</Label>
            <Dropdown
                placeholder="Pick the file to replace"
                value={fromFileName}
                onOptionSelect={(_, d) => onFromFileChange(d.optionValue || "")}
            >
                {linkedFileOptions.map(f => <Option key={f.id} value={f.id}>{f.name}</Option>)}
            </Dropdown>

            <Label style={{ ...labelStyle, marginTop: "8px" }}>New File:</Label>
            <Dropdown
                placeholder="Pick the replacement file"
                value={toFileName}
                onOptionSelect={(_, d) => onToFileChange(d.optionValue || "", d.optionText || "")}
            >
                {allFiles.map(f => <Option key={f.id} value={f.id}>{f.name}</Option>)}
            </Dropdown>

            <div style={{ marginTop: "8px" }}>
                {isRePointing
                    ? <Spinner size="tiny" label="Re-pointing..." />
                    : <Button appearance="primary" onClick={onRePoint}>Re-point Links</Button>
                }
            </div>
        </div>
    );
};

export default RePointLinksPanel;
import * as React from "react";
import { Button, Dropdown, Option, Input, Label } from "@fluentui/react-components";

export interface ExcelFile {
  id: string;
  name: string;
}

interface ExcelFileSelectorProps {
  files: ExcelFile[];
  sheet: string;
  range: string;
  hasRangeData: boolean;
  linkMode: "range" | "chart";
  onSelectFile: (id: string, name: string) => void;
  onSheetChange: (sheet: string) => void;
  onRangeChange: (range: string) => void;
  onFetchRange: () => void;
  onLinkToSlide: () => void;
}

const labelStyle: React.CSSProperties = { display: "block", marginBottom: "4px", fontWeight: "bold" };

const ExcelFileSelector: React.FC<ExcelFileSelectorProps> = ({
  files,
  sheet,
  range,
  hasRangeData,
  linkMode,
  onSelectFile,
  onSheetChange,
  onRangeChange,
  onFetchRange,
  onLinkToSlide,
}) => {
  if (files.length === 0) return null;

  return (
    <div style={{ marginTop: "16px" }}>
      <Label style={labelStyle}>Excel File:</Label>
      <Dropdown
        placeholder="Select a file"
        onOptionSelect={(_, d) => onSelectFile(d.optionValue || "", d.optionText || "")}
      >
        {files.map(f => <Option key={f.id} value={f.id}>{f.name}</Option>)}
      </Dropdown>

      <Label style={{ ...labelStyle, marginTop: "8px" }}>Sheet:</Label>
      <Input value={sheet} onChange={(_, d) => onSheetChange(d.value)} />

      {linkMode === "range" && (
        <>
          <Label style={{ ...labelStyle, marginTop: "8px" }}>Range:</Label>
          <Input value={range} onChange={(_, d) => onRangeChange(d.value)} />

          <div style={{ marginTop: "8px", display: "flex", gap: "8px" }}>
            <Button appearance="primary" onClick={onFetchRange}>Fetch Data</Button>
            {hasRangeData && <Button appearance="primary" onClick={onLinkToSlide}>Link to Slide</Button>}
          </div>
        </>
      )}
    </div>
  );
};

export default ExcelFileSelector;

import * as React from "react";
import { Button, Dropdown, Option, Label, Spinner } from "@fluentui/react-components";
import { getCharts } from "../graphService";

interface ChartLinkPanelProps {
  token: string;
  fileId: string;
  sheet: string;
  onFetchPreview: (chartName: string) => void;
  onLinkToSlide: (chartName: string) => void;
}

const ChartLinkPanel: React.FC<ChartLinkPanelProps> = ({ token, fileId, sheet, onFetchPreview, onLinkToSlide }) => {
  const [charts, setCharts] = React.useState<{ id: string; name: string }[]>([]);
  const [selectedChartName, setSelectedChartName] = React.useState("");
  const [loading, setLoading] = React.useState(false);
  const [error, setError] = React.useState<string | null>(null);

  React.useEffect(() => {
    if (!token || !fileId || !sheet) {
        setCharts([]);
        setSelectedChartName("");
        return;
    }
    setLoading(true);
    setError(null);
    getCharts(token, fileId, sheet)
      .then(fetchedCharts => {
        setCharts(fetchedCharts);
        if (fetchedCharts.length > 0) {
          setSelectedChartName(fetchedCharts[0].name);
        } else {
          setSelectedChartName("");
        }
      })
      .catch(err => setError(err.message))
      .finally(() => setLoading(false));
  }, [token, fileId, sheet]);

  if (!fileId) return null;

  return (
    <div style={{ padding: "10px", border: "1px solid #eee", marginTop: "10px", borderRadius: "4px" }}>
      <Label style={{ fontWeight: "bold", display: "block", marginBottom: "8px" }}>Select Chart:</Label>
      {loading && <Spinner size="tiny" />}
      {error && <div style={{ color: "#d13438", fontSize: "12px" }}>{error}</div>}
      
      {!loading && charts.length === 0 && !error && (
        <div style={{ fontSize: "12px", color: "#666", marginBottom: "8px" }}>No charts found in this sheet.</div>
      )}

      {!loading && charts.length > 0 && (
        <>
          <Dropdown
            value={selectedChartName}
            selectedOptions={[selectedChartName]}
            onOptionSelect={(_, data) => setSelectedChartName(data.optionValue || "")}
            style={{ width: "100%", marginBottom: "8px" }}
          >
            {charts.map(c => (
              <Option key={c.id} value={c.name}>{c.name}</Option>
            ))}
          </Dropdown>
          <div style={{ display: "flex", gap: "8px" }}>
            <Button appearance="secondary" onClick={() => onFetchPreview(selectedChartName)} disabled={!selectedChartName}>Preview Chart</Button>
            <Button appearance="primary" onClick={() => onLinkToSlide(selectedChartName)} disabled={!selectedChartName}>Link Chart to Slide</Button>
          </div>
        </>
      )}
    </div>
  );
};

export default ChartLinkPanel;
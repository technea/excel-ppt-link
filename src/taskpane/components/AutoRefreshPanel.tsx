import * as React from "react";
import { makeStyles, Switch, SpinButton } from "@fluentui/react-components";
import { Timer24Regular } from "@fluentui/react-icons";

interface AutoRefreshPanelProps {
  enabled: boolean;
  intervalMinutes: number;
  onConfigChange: (enabled: boolean, intervalMinutes: number) => void;
  isUpdating: boolean;
}

const useStyles = makeStyles({
  container: {
    padding: "16px",
    backgroundColor: "#f5f5f5",
    borderRadius: "8px",
    marginBottom: "16px",
    display: "flex",
    flexDirection: "column",
    gap: "10px",
  },
  headerRow: {
    display: "flex",
    alignItems: "center",
    gap: "8px",
    fontWeight: "bold",
  },
  controlsRow: {
    display: "flex",
    alignItems: "center",
    gap: "16px",
  },
});

const AutoRefreshPanel: React.FC<AutoRefreshPanelProps> = ({
  enabled,
  intervalMinutes,
  onConfigChange,
  isUpdating,
}) => {
  const styles = useStyles();

  return (
    <div className={styles.container}>
      <div className={styles.headerRow}>
        <Timer24Regular />
        <span>Background Auto-Refresh</span>
      </div>
      <div className={styles.controlsRow}>
        <Switch
          checked={enabled}
          onChange={(_, data) => onConfigChange(data.checked, intervalMinutes)}
          label={enabled ? "Enabled" : "Disabled"}
        />
        <div style={{ display: "flex", alignItems: "center", gap: "8px" }}>
          <span>Interval (min):</span>
          <SpinButton
            value={intervalMinutes}
            min={1}
            max={60}
            disabled={!enabled}
            onChange={(_, data) => {
              if (data.value !== undefined && data.value !== null) {
                onConfigChange(enabled, data.value);
              }
            }}
            style={{ width: "80px" }}
          />
        </div>
      </div>
      {enabled && (
        <div style={{ fontSize: "12px", color: isUpdating ? "blue" : "#666" }}>
          {isUpdating ? "Refreshing now..." : `Links will auto-update every ${intervalMinutes} minute(s) while the taskpane is open.`}
        </div>
      )}
    </div>
  );
};

export default AutoRefreshPanel;

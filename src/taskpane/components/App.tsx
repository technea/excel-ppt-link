import * as React from "react";
import Header from "./Header";
import HeroList, { HeroListItem } from "./HeroList";
import LoginSection from "./LoginSection";
import ExcelFileSelector from "./ExcelFileSelector";
import DataPreview from "./DataPreview";
import LinkedRangesList from "./LinkedRangesList";
import RePointLinksPanel from "./Repointlinkspanel";
import ChartLinkPanel from "./ChartLinkPanel";
import { makeStyles, Switch } from "@fluentui/react-components";
import { Ribbon24Regular, LockOpen24Regular, DesignIdeas24Regular } from "@fluentui/react-icons";
import { getAccessToken } from "../auth";
import { getUserFiles, getExcelRange, getChartImage } from "../graphService";
import { saveLinks, getLinks, LinkRecord, getAutoRefreshConfig, saveAutoRefreshConfig, AutoRefreshConfig } from "../linkService";
import AutoRefreshPanel from "./AutoRefreshPanel";

interface AppProps { title: string; }

const useStyles = makeStyles({
  root: { minHeight: "100vh", padding: "10px" },
  status: { marginTop: "8px", fontSize: "13px" },
});

const App: React.FC<AppProps> = (props) => {
  const styles = useStyles();
  const [status, setStatus] = React.useState("");
  const [token, setToken] = React.useState("");
  const [files, setFiles] = React.useState<{ id: string; name: string }[]>([]);
  const [selectedFileId, setSelectedFileId] = React.useState("");
  const [selectedFileName, setSelectedFileName] = React.useState("");
  const [sheet, setSheet] = React.useState("Sheet1");
  const [range, setRange] = React.useState("A1:C10");
  const [rangeData, setRangeData] = React.useState<any>(null);
  const [links, setLinks] = React.useState<LinkRecord[]>([]);
  const [updating, setUpdating] = React.useState<string | null>(null);
  const [linkMode, setLinkMode] = React.useState<"range" | "chart">("range");
  const [chartPreview, setChartPreview] = React.useState<string | null>(null);
  const [autoRefreshConfig, setAutoRefreshConfig] = React.useState<AutoRefreshConfig>({ enabled: false, intervalMinutes: 1 });
  const [isUpdatingAll, setIsUpdatingAll] = React.useState(false);

  const listItems: HeroListItem[] = [
    { icon: <Ribbon24Regular />, primaryText: "Achieve more with Office integration" },
    { icon: <LockOpen24Regular />, primaryText: "Unlock features and functionality" },
    { icon: <DesignIdeas24Regular />, primaryText: "Create and visualize like a pro" },
  ];

  React.useEffect(() => {
    getLinks().then(setLinks).catch(console.error);
    getAutoRefreshConfig().then(setAutoRefreshConfig).catch(console.error);
  }, []);

  const handleLogin = async () => {
    setStatus("Logging in...");
    try {
      const t = await getAccessToken();
      setToken(t);
      setStatus("Logged in! Loading Excel files...");
      const fileList = await getUserFiles(t);
      setFiles(fileList);
      setStatus("Found " + fileList.length + " Excel file(s)");
    } catch (err) {
      setStatus("Error: " + (err as Error).message);
    }
  };

  const normalizeValues = (values: any[][]): string[][] => {
    if (!values || values.length === 0) return [];

    // Check if almost all data is just in the first column
    let isSingleColumnPasted = true;
    for (const row of values) {
      if (row && row.length > 1) {
        for (let i = 1; i < row.length; i++) {
          if (row[i] !== null && row[i] !== undefined && String(row[i]).trim() !== "") {
            isSingleColumnPasted = false;
            break;
          }
        }
      }
    }

    let result: string[][] = [];
    if (isSingleColumnPasted) {
      result = values.map(row => {
        const cell = row[0] != null ? String(row[0]).trim() : "";
        if (!cell) return [""];
        if (cell.includes("\t")) return cell.split("\t");
        return cell.split(/\s+/);
      });
    } else {
      result = values.map(row => row.map(c => c != null ? String(c) : ""));
    }

    // Filter out rows that are completely empty
    result = result.filter(row => row.some(cell => cell.trim() !== ""));

    // Filter out columns that are completely empty
    if (result.length > 0) {
      const colCount = result[0].length;
      const colsToKeep: number[] = [];
      for (let c = 0; c < colCount; c++) {
        let hasData = false;
        for (let r = 0; r < result.length; r++) {
          if (result[r][c] && result[r][c].trim() !== "") {
            hasData = true;
            break;
          }
        }
        if (hasData) {
          colsToKeep.push(c);
        }
      }
      if (colsToKeep.length > 0 && colsToKeep.length < colCount) {
        result = result.map(row => colsToKeep.map(c => row[c] || ""));
      }
    }

    return result;
  };

  const handleFetchRange = async () => {
    if (!selectedFileId) { setStatus("Select a file first!"); return; }
    setStatus("Fetching data...");
    try {
      const data = await getExcelRange(token, selectedFileId, sheet, range);
      data.values = normalizeValues(data.values);
      setRangeData(data);
      setStatus("Data fetched!");
    } catch (err) {
      setStatus("Error: " + (err as Error).message);
    }
  };

  const handleFetchChartPreview = async (chartName: string) => {
    setStatus("Fetching chart preview...");
    try {
      const base64 = await getChartImage(token, selectedFileId, sheet, chartName);
      setChartPreview(base64);
      setStatus("Chart preview loaded.");
    } catch (err) {
      setStatus("Error: " + (err as Error).message);
    }
  };

  /**
   * Returns a {left, top} grid position for a new shape on the slide.
   * 2-column layout so every linked dataset sits in its own dedicated
   * area — all shapes always visible, no overlap, professional look.
   */
  const getShapePosition = (
    slideIndex: number,
    shapeW: number,
    shapeH: number,
    existingLinks: typeof links
  ): { left: number; top: number } => {
    const onThisSlide = existingLinks.filter(l => l.slideIndex === slideIndex);
    const index = onThisSlide.length;
    const gap = 20;
    const col = index % 2;
    const row = Math.floor(index / 2);
    return {
      left: gap + col * (shapeW + gap),
      top: gap + row * (shapeH + gap),
    };
  };

  /**
   * Creates a styled PowerPoint table shape from a 2-D values array.
   * Row 0 is treated as the header: blue background, white bold text.
   * Odd data rows get a light-blue tint for easy reading.
   * Returns the new shape's name so the caller can store it.
   *
   * IMPORTANT: In the PowerPoint JS API, TableCell.text is READ-ONLY.
   * Text must always be set via cell.getTextRange().text.
   */
  const buildTableOnSlide = async (
    context: PowerPoint.RequestContext,
    slide: PowerPoint.Slide,
    values: string[][],
    left: number,
    top: number,
    width: number
  ): Promise<string> => {
    const rowCount = values.length;
    let colCount = 1;
    for (const r of values) {
      if (r && r.length > colCount) colCount = r.length;
    }

    // Build a perfectly rectangular 2D array of strings (no undefined)
    const cleanValues: string[][] = [];
    for (let r = 0; r < rowCount; r++) {
      const row: string[] = [];
      for (let c = 0; c < colCount; c++) {
        row.push(values[r]?.[c] != null ? String(values[r][c]) : "");
      }
      cleanValues.push(row);
    }

    const rowH = 30;
    const height = Math.max(rowCount * rowH, 60);
    const shapeName = "LinkedTable_" + Date.now();

    // Pass the text values directly during table creation!
    const tableShape = slide.shapes.addTable(rowCount, colCount, {
      left, top, width, height, values: cleanValues
    } as any);
    tableShape.name = shapeName;
    await context.sync();

    // Iterate just to apply formatting (background colors & fonts)
    for (let r = 0; r < rowCount; r++) {
      for (let c = 0; c < colCount; c++) {
        const cell = (tableShape as any).table.getCell(r, c);

        if (r === 0) {
          // Header row
          cell.fill.setSolidColor("0078D4");
          if (cell.font) {
            cell.font.bold = true;
            cell.font.color = "FFFFFF";
            cell.font.size = 11;
          }
        } else if (r % 2 === 1) {
          // Odd data rows
          cell.fill.setSolidColor("EBF3FB");
          if (cell.font) cell.font.size = 10;
        } else {
          // Even data rows
          cell.fill.setSolidColor("FFFFFF");
          if (cell.font) cell.font.size = 10;
        }
      }
    }
    await context.sync();
    return shapeName;
  };


  const handleLinkChartToSlide = async (chartName: string) => {

    setStatus("Linking chart to slide...");
    let targetSlideIndex = 0;
    try {
      await PowerPoint.run(async (context) => {
        const selected = context.presentation.getSelectedSlides();
        selected.load("items/index");
        await context.sync();
        if (selected.items.length > 0) targetSlideIndex = selected.items[0].index;
      });
    } catch (e) {
      console.warn("Could not get active slide, defaulting to 0", e);
    }
    try {
      const base64 = await getChartImage(token, selectedFileId, sheet, chartName);
      const existingLink = links.find(l =>
        l.excelFileId === selectedFileId && l.sheet === sheet && l.chartName === chartName && l.slideIndex === targetSlideIndex
      );

      if (existingLink) {
        // ── Update existing chart image in-place (keep its position) ─────────
        let shapeRecreated = false;
        await PowerPoint.run(async (context) => {
          const slide = context.presentation.slides.getItemAt(existingLink.slideIndex);
          const shapes = slide.shapes;
          shapes.load("items/name");
          await context.sync();

          const myShape = shapes.items.find(s => s.name === existingLink.shapeName);
          if (myShape) {
            myShape.fill.setImage(base64);
            await context.sync();
          } else {
            // Recreate at its original grid slot
            const pos = getShapePosition(existingLink.slideIndex, 420, 280, links.filter(l => l.id !== existingLink.id));
            const newShape = slide.shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle);
            newShape.name = existingLink.shapeName;
            newShape.left = pos.left; newShape.top = pos.top;
            newShape.width = 420; newShape.height = 280;
            newShape.lineFormat.visible = false;
            newShape.fill.setImage(base64);
            await context.sync();
            shapeRecreated = true;
          }
        });
        const updatedLinks = links.map(l => l.id === existingLink.id
          ? { ...l, lastUpdated: new Date().toLocaleString(), status: "ok" as const, errorMsg: null }
          : l
        );
        await saveLinks(updatedLinks);
        setLinks(updatedLinks);
        setStatus(shapeRecreated ? "Shape recreated!" : "Chart updated!");
        return;
      }

      // ── New link: place at next available grid slot ──────────────────────
      await PowerPoint.run(async (context) => {
        const slide = context.presentation.slides.getItemAt(targetSlideIndex);
        const shapes = slide.shapes;
        shapes.load("items/name");
        await context.sync();

        const pos = getShapePosition(targetSlideIndex, 420, 280, links);
        const shapeName = "LinkedChart_" + Date.now();
        const shape = shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle);
        shape.name = shapeName;
        shape.left = pos.left; shape.top = pos.top;
        shape.width = 420; shape.height = 280;
        shape.lineFormat.visible = false;
        shape.fill.setImage(base64);
        await context.sync();

        const newLink: LinkRecord = {
          id: Date.now().toString(),
          excelFileId: selectedFileId,
          excelFileName: selectedFileName,
          sheet, range: chartName, slideIndex: targetSlideIndex, shapeName,
          lastUpdated: new Date().toLocaleString(),
          status: "ok", errorMsg: null,
          linkType: "chart", chartName
        };
        const updatedLinks = [...links, newLink];
        await saveLinks(updatedLinks);
        setLinks(updatedLinks);
        setStatus("Linked! Chart placed on slide.");
      });
    } catch (err) {
      console.error("handleLinkChartToSlide failed:", err);
      setStatus("Error linking chart: " + (err as Error).message);
    }
  };


  const handleLinkToSlide = async () => {
    if (!selectedFileId || !rangeData) { setStatus("Fetch data first!"); return; }
    setStatus("Linking to slide...");
    let targetSlideIndex = 0;
    try {
      await PowerPoint.run(async (context) => {
        const selected = context.presentation.getSelectedSlides();
        selected.load("items/index");
        await context.sync();
        if (selected.items.length > 0) targetSlideIndex = selected.items[0].index;
      });
    } catch (e) {
      console.warn("Could not get active slide, defaulting to 0", e);
    }
    try {
      const values = rangeData.values as string[][];
      if (!values || values.length === 0) { setStatus("No data in range."); return; }

      // If this exact file+sheet+range+slide is already linked → refresh in place
      const existingLink = links.find(l =>
        l.excelFileId === selectedFileId &&
        l.sheet === sheet &&
        l.range === range &&
        l.slideIndex === targetSlideIndex
      );

      if (existingLink) {
        // Delete old shape (could be an old textbox) and recreate as a proper table
        let newShapeName = existingLink.shapeName;
        await PowerPoint.run(async (context) => {
          const slide = context.presentation.slides.getItemAt(existingLink.slideIndex);
          const shapes = slide.shapes;
          shapes.load("items/name,items/left,items/top,items/width");
          await context.sync();

          const oldShape = shapes.items.find(s => s.name === existingLink.shapeName);
          let left = 20, top = 20, width = 420;
          if (oldShape) {
            left = oldShape.left; top = oldShape.top; width = oldShape.width;
            oldShape.delete();
            await context.sync();
          }
          newShapeName = await buildTableOnSlide(context, slide, values, left, top, width);
        });
        const updatedLinks = links.map(l => l.id === existingLink.id
          ? { ...l, shapeName: newShapeName, lastUpdated: new Date().toLocaleString(), status: "ok" as const, errorMsg: null }
          : l
        );
        await saveLinks(updatedLinks);
        setLinks(updatedLinks);
        setStatus("Table refreshed on slide!");
        return;
      }

      // ── Brand-new link → place at next available grid slot ───────────────
      let shapeName = "";
      await PowerPoint.run(async (context) => {
        const slide = context.presentation.slides.getItemAt(targetSlideIndex);
        const shapes = slide.shapes;
        shapes.load("items/name");
        await context.sync();

        const shapeH = Math.max(values.length * 28, 56);
        const pos = getShapePosition(targetSlideIndex, 420, shapeH, links);
        shapeName = await buildTableOnSlide(context, slide, values, pos.left, pos.top, 420);
      });

      const newLink: LinkRecord = {
        id: Date.now().toString(),
        excelFileId: selectedFileId,
        excelFileName: selectedFileName,
        sheet, range, slideIndex: targetSlideIndex, shapeName,
        lastUpdated: new Date().toLocaleString(),
        status: "ok", errorMsg: null,
        linkType: "range", chartName: null,
      };
      const updatedLinks = [...links, newLink];
      await saveLinks(updatedLinks);
      setLinks(updatedLinks);
      setStatus("Linked! Table placed on slide.");
    } catch (err) {
      console.error("handleLinkToSlide failed:", err);
      const officeErr = err as { message?: string; code?: string };
      const detail = officeErr?.code ? ` (${officeErr.code})` : "";
      setStatus("Error: " + (officeErr?.message || "Unknown error") + detail);
    }
  };


  // Classify an error so the message tells the user something useful,
  // e.g. distinguishing "file moved/deleted" (404) from a bad range (400) or network blip.
  const describeRefreshError = (err: unknown): string => {
    const e = err as { status?: number; message?: string; name?: string };
    const statusCode = e?.status;
    const message = e?.message || "Unknown error";

    if (statusCode === 404) {
      return "Excel file not found — it may have been moved or deleted.";
    }
    if (statusCode === 400) {
      return `Invalid range or sheet ("${message}"). Check it still exists.`;
    }
    if (statusCode === 401 || statusCode === 403) {
      return "Not authorized — try logging in again.";
    }
    if (statusCode !== undefined) {
      return `Request failed (${statusCode}): ${message}`;
    }
    if (/network|fetch failed|Failed to fetch/i.test(message)) {
      return "Network error — check your connection and try again.";
    }
    return message;
  };

  const updateLink = async (link: LinkRecord) => {
    if (!token) { setStatus("Log in first!"); return; }
    setUpdating(link.id);
    try {
      if (link.linkType === "chart") {
        const base64 = await getChartImage(token, link.excelFileId, link.sheet, link.chartName!);
        await PowerPoint.run(async (context) => {
          const slide = context.presentation.slides.getItemAt(link.slideIndex);
          const shapes = slide.shapes;
          shapes.load("items/name");
          await context.sync();

          // Only update this shape — leave all other shapes exactly as they are
          const myShape = shapes.items.find(s => s.name === link.shapeName);
          if (myShape) {
            myShape.fill.setImage(base64);
            await context.sync();
          } else {
            throw new Error("Shape not found on slide. Click 'Link to Slide' again to recreate it.");
          }
        });
      } else {
        const data = await getExcelRange(token, link.excelFileId, link.sheet, link.range);
        const values = normalizeValues(data.values) as string[][];
        // Delete the old shape (may be a textbox from older versions) and
        // replace with a styled table so it always looks professional.
        let newShapeName = link.shapeName;
        await PowerPoint.run(async (context) => {
          const slide = context.presentation.slides.getItemAt(link.slideIndex);
          const shapes = slide.shapes;
          shapes.load("items/name,items/left,items/top,items/width");
          await context.sync();

          const oldShape = shapes.items.find(s => s.name === link.shapeName);
          let left = 20, top = 20, width = 420;
          if (oldShape) {
            left = oldShape.left; top = oldShape.top; width = oldShape.width;
            oldShape.delete();
            await context.sync();
          } else {
            throw new Error("Shape not found on slide. Click 'Link to Slide' again to recreate it.");
          }
          newShapeName = await buildTableOnSlide(context, slide, values, left, top, width);
        });
        // Update the stored shapeName since we recreated the shape
        setLinks(prev => {
          const updatedLinks = prev.map(l => l.id === link.id
            ? { ...l, shapeName: newShapeName, lastUpdated: new Date().toLocaleString(), status: "ok" as const, errorMsg: null }
            : l
          );
          saveLinks(updatedLinks).catch(console.error);
          return updatedLinks;
        });
        setStatus("Link updated!");
        setUpdating(null);
        return;
      }
      setLinks(prev => {
        const updatedLinks = prev.map(l => l.id === link.id
          ? { ...l, lastUpdated: new Date().toLocaleString(), status: "ok" as const, errorMsg: null }
          : l
        );
        saveLinks(updatedLinks).catch(console.error);
        return updatedLinks;
      });
      setStatus("Link updated!");
    } catch (err) {
      const friendlyMessage = describeRefreshError(err);
      setLinks(prev => {
        const updatedLinks = prev.map(l => l.id === link.id
          ? { ...l, status: "error" as const, errorMsg: friendlyMessage }
          : l
        );
        saveLinks(updatedLinks).catch(console.error);
        return updatedLinks;
      });
      setStatus("Error: " + friendlyMessage);
    }
    setUpdating(null);
  };

  const handleUpdateAll = async () => {
    if (links.length === 0) { setStatus("No links yet!"); return; }
    setIsUpdatingAll(true);
    setStatus("Updating all links...");
    for (const link of links) { await updateLink(link); }
    setStatus("All " + links.length + " link(s) updated!");
    setIsUpdatingAll(false);
  };

  React.useEffect(() => {
    let intervalId: ReturnType<typeof setInterval> | null = null;

    if (autoRefreshConfig.enabled && token) {
      const intervalMs = autoRefreshConfig.intervalMinutes * 60 * 1000;
      intervalId = setInterval(() => {
        if (!isUpdatingAll && links.length > 0) {
          handleUpdateAll().catch(console.error);
        }
      }, intervalMs);
    }

    return () => {
      if (intervalId) clearInterval(intervalId);
    };
  }, [autoRefreshConfig, token, isUpdatingAll, links]);

  const handleDeleteLink = async (id: string) => {
    setStatus("Deleting link...");
    const linkToDelete = links.find(l => l.id === id);
    const updatedLinks = links.filter(l => l.id !== id);
    try {
      await saveLinks(updatedLinks);
      setLinks(updatedLinks);

      // Clear the task pane preview as well
      setRangeData(null);
      setChartPreview(null);

      if (linkToDelete) {
        await PowerPoint.run(async (context) => {
          const slide = context.presentation.slides.getItemAt(linkToDelete.slideIndex);
          const shapes = slide.shapes;
          shapes.load("items/name");
          await context.sync();

          const shape = shapes.items.find(s => s.name === linkToDelete.shapeName);
          if (shape) {
            shape.delete();
            await context.sync();
          } else {
            throw new Error("Shape not found on slide. It may have already been deleted.");
          }
        });
      }
      setStatus("Link and shape deleted successfully.");
    } catch (err) {
      // If deleting the shape fails (e.g. presentation closed), we still removed the link from state
      setStatus("Link removed from list. (Shape deletion notice: " + (err as Error).message + ")");
    }
  };

  // ---- Phase 6: Template Behaviour — re-point links to a new Excel file ----
  const [rePointFromFileId, setRePointFromFileId] = React.useState("");
  const [rePointToFileId, setRePointToFileId] = React.useState("");
  const [rePointToFileName, setRePointToFileName] = React.useState("");
  const [rePointing, setRePointing] = React.useState(false);

  const handleRePointLinks = async () => {
    if (!rePointFromFileId || !rePointToFileId) {
      setStatus("Pick both the old file and the new file first!");
      return;
    }
    if (rePointFromFileId === rePointToFileId) {
      setStatus("Old file and new file are the same — nothing to re-point.");
      return;
    }
    const affected = links.filter(l => l.excelFileId === rePointFromFileId);
    if (affected.length === 0) {
      setStatus("No links found pointing at that file.");
      return;
    }

    setRePointing(true);
    setStatus(`Re-pointing ${affected.length} link(s) to ${rePointToFileName}...`);

    const updatedLinks = links.map(l =>
      l.excelFileId === rePointFromFileId
        ? {
          ...l,
          excelFileId: rePointToFileId,
          excelFileName: rePointToFileName,
          status: "ok" as const,
          errorMsg: null,
          lastUpdated: null,
        }
        : l
    );

    try {
      await saveLinks(updatedLinks);
      setLinks(updatedLinks);
      setStatus(
        `Re-pointed ${affected.length} link(s) to ${rePointToFileName}. ` +
        `Click "Update All Links" to pull the new data onto your slides.`
      );
      setRePointFromFileId("");
      setRePointToFileId("");
      setRePointToFileName("");
    } catch (err) {
      setStatus("Error saving re-pointed links: " + (err as Error).message);
    }
    setRePointing(false);
  };

  // Distinct list of files currently referenced by at least one link.
  const linkedFileOptions = React.useMemo(() => {
    const seen = new Map<string, string>();
    for (const l of links) {
      if (!seen.has(l.excelFileId)) seen.set(l.excelFileId, l.excelFileName);
    }
    return Array.from(seen.entries()).map(([id, name]) => ({ id, name }));
  }, [links]);

  return (
    <div className={styles.root}>
      <Header logo="assets/logo-filled.png" title={props.title} message="Welcome" />
      <HeroList message="Excel to PowerPoint Live Link" items={listItems} />

      <LoginSection isLoggedIn={!!token} onLogin={handleLogin} />

      <div style={{ marginTop: "16px", marginBottom: "8px" }}>
        <Switch
          checked={linkMode === "chart"}
          onChange={(_, data) => {
            const next = data.checked ? "chart" : "range";
            setLinkMode(next);
            // Clear the stale preview from the mode we're leaving
            if (next === "chart") {
              setRangeData(null);
            } else {
              setChartPreview(null);
            }
          }}
          label={`Linking Mode: ${linkMode === "chart" ? "Chart" : "Range"}`}
        />
      </div>

      <ExcelFileSelector
        files={files}
        sheet={sheet}
        range={range}
        hasRangeData={!!rangeData}
        linkMode={linkMode}
        onSelectFile={(id, name) => {
          setSelectedFileId(id);
          setSelectedFileName(name);
          // Clear both previews when a new file is selected
          setRangeData(null);
          setChartPreview(null);
        }}
        onSheetChange={(s) => {
          setSheet(s);
          // Clear both previews when sheet changes
          setRangeData(null);
          setChartPreview(null);
        }}
        onRangeChange={setRange}
        onFetchRange={handleFetchRange}
        onLinkToSlide={handleLinkToSlide}
      />

      {linkMode === "chart" && (
        <ChartLinkPanel
          token={token}
          fileId={selectedFileId}
          sheet={sheet}
          onFetchPreview={handleFetchChartPreview}
          onLinkToSlide={handleLinkChartToSlide}
        />
      )}

      {linkMode === "range" && <DataPreview values={rangeData?.values} />}
      {linkMode === "chart" && chartPreview && (
        <div style={{ marginTop: "10px", border: "1px solid #ccc", padding: "4px" }}>
          <img src={`data:image/png;base64,${chartPreview}`} style={{ maxWidth: "100%", display: "block" }} />
        </div>
      )}

      <LinkedRangesList
        links={links}
        updatingId={updating}
        onRefreshLink={updateLink}
        onUpdateAll={handleUpdateAll}
        onDeleteLink={handleDeleteLink}
      />

      <AutoRefreshPanel
        enabled={autoRefreshConfig.enabled}
        intervalMinutes={autoRefreshConfig.intervalMinutes}
        onConfigChange={(enabled, intervalMinutes) => {
          const newConfig = { enabled, intervalMinutes };
          setAutoRefreshConfig(newConfig);
          saveAutoRefreshConfig(newConfig).catch(console.error);
        }}
        isUpdating={isUpdatingAll}
      />

      <RePointLinksPanel
        linkedFileOptions={linkedFileOptions}
        allFiles={files}
        fromFileId={rePointFromFileId}
        toFileId={rePointToFileId}
        toFileName={rePointToFileName}
        isRePointing={rePointing}
        onFromFileChange={setRePointFromFileId}
        onToFileChange={(id, name) => { setRePointToFileId(id); setRePointToFileName(name); }}
        onRePoint={handleRePointLinks}
      />

      <p className={styles.status}>{status}</p>
    </div>
  );
};

export default App;
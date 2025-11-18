'use client';

import { useEffect, useRef, useState } from "react";
import { Canvas as FabricCanvas, Image as FabricImage, Textbox, Rect, Circle } from "fabric";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Card } from "@/components/ui/card";
import { Separator } from "@/components/ui/separator";
import { Slider } from "@/components/ui/slider";
import { saveAs } from "file-saver";
import { Type, Square, Circle as CircleIcon, Download, Trash2, Hash, Image as ImageIcon, MapPin } from "lucide-react";
import { toast } from "sonner";
import * as DOCX from "docx";
const DX: any = (DOCX as any).default ?? (DOCX as any); // 👈 usa siempre DX en vez de DOCX
interface RaffleEditorProps {
  imageUrl: string;
  onBack: () => void;
}
const DOCX_IS_V8 = !!(DX as any).ImageRun;

// Enums con fallbacks (una sola vez)
const widthType   = DX.WidthType       ?? { PERCENTAGE: "pct", DXA: "dxa" };
const alignType   = DX.AlignmentType   ?? { CENTER: "center" };
const tableLayout = DX.TableLayoutType ?? { FIXED: "fixed" };

// Fábricas para unificar diferencias v7/v8
const makeImageRun = (doc: any, bytes: Uint8Array, width: number, height: number) =>
  DOCX_IS_V8
    ? new DX.ImageRun({ data: bytes, transformation: { width, height } })
    : DX.Media.addImage(doc, bytes, width, height);

const makeParagraph = (children: any[] = [], alignment?: any) =>
  new DX.Paragraph({ children, alignment });

const makeTableCell = (children: any[], cellWtw: number) =>
  new DX.TableCell({ width: { size: cellWtw, type: widthType.DXA }, children });

const makeTable = (rows: any[], columnWidthsTwips: number[]) =>
  new DX.Table({
    width: { size: 100, type: widthType.PERCENTAGE }, // 100% de ancho
    layout: tableLayout.FIXED,
    columnWidths: columnWidthsTwips,
    rows,
  });
/* ==== helpers ==== */
const PREVIEW_PADDING_PX = 20;
const PREVIEW_GUTTER_PX  = 20;
const PX_TO_MM = 25.4 / 96;
const mmToTwip = (mm: number) => Math.round((mm / 25.4) * 1440);
const dataURLtoUint8Array = (dataURL: string) => {
  const base64 = dataURL.split(",")[1];
  const bin = atob(base64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
};
// conversión “aprox” de px CSS a mm (96 dpi típicos de navegador)
const MM_PER_PX = 25.4 / 96;

export const RaffleEditor = ({ imageUrl, onBack }: RaffleEditorProps) => {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const [fabricCanvas, setFabricCanvas] = useState<FabricCanvas | null>(null);
  const [activeTool, setActiveTool] = useState<"select" | "text" | "rectangle" | "circle" | "mark-position">("select");
  const [numberConfig, setNumberConfig] = useState({ start: 1, quantity: 10, color1: "#000000",color2: "#000000", });
  const [numberPositions, setNumberPositions] = useState<{
    position1: { x: number; y: number; align: string } | null;
    position2: { x: number; y: number; align: string } | null;
  }>({ position1: null, position2: null });
  const [isMarkingPosition, setIsMarkingPosition] = useState<1 | 2 | null>(null);
  const [raffleScale, setRaffleScale] = useState(1);
  const [baseObjects, setBaseObjects] = useState<any[]>([]);

  // snapshot y medidas para export DOCX
  const lastSnapshotRef = useRef<{
    baseDataURL: string;
    minX: number; minY: number; baseW: number; baseH: number; SNAP_MULT: number;
  } | null>(null);

  /* ===== init canvas ===== */
  useEffect(() => {
    if (!canvasRef.current) return;

    const canvas = new FabricCanvas(canvasRef.current, {
      width: 800,
      height: 600,
      backgroundColor: "#ffffff",
      enableRetinaScaling: false, // evita “crecimiento” por retina
    });

    FabricImage.fromURL(imageUrl, { crossOrigin: "anonymous" }).then((img) => {
      const scale = Math.min(canvas.width! / img.width!, canvas.height! / img.height!);
      img.scale(scale * 0.9);
      img.set({
        left: canvas.width! / 2 - (img.width! * scale * 0.9) / 2,
        top: canvas.height! / 2 - (img.height! * scale * 0.9) / 2,
        originX: "left",
        originY: "top",
        selectable: true,
      });
      canvas.add(img);
      canvas.renderAll();
    });

    const onDown = (e: any) => {
      if (isMarkingPosition && e.pointer) {
        const key = isMarkingPosition === 1 ? "position1" : "position2";
        setNumberPositions((prev) => ({
          ...prev,
          [key]: { x: e.pointer.x, y: e.pointer.y, align: "left" },
        }));

        const marker = new Circle({
          left: e.pointer.x - 10,
          top: e.pointer.y - 10,
          radius: 10,
          fill: "transparent",
          stroke: "#8B2635",
          strokeWidth: 3,
          selectable: false,
          evented: false,
          name: `marker-${isMarkingPosition}`,
        });
        canvas.add(marker);
        canvas.renderAll();

        toast.success(`Posición ${isMarkingPosition} marcada`);
        setIsMarkingPosition(null);
        setActiveTool("select");
      }
    };
    canvas.on("mouse:down", onDown);

    setFabricCanvas(canvas);
    toast.success("Editor listo. Marca las dos posiciones donde irán los números");

    return () => {
      canvas.off("mouse:down", onDown);
      canvas.dispose();
    };
  }, [imageUrl, isMarkingPosition]);

  useEffect(() => {
    if (!fabricCanvas) return;
    fabricCanvas.isDrawingMode = false;
  }, [activeTool, fabricCanvas]);

  /* ===== tools ===== */
  const handleToolClick = (tool: typeof activeTool) => {
    setActiveTool(tool);
    if (!fabricCanvas) return;

    if (tool === "text") {
      const t = new Textbox("Texto", { left: 100, top: 100, fontSize: 24, fill: "#000", fontFamily: "Arial" });
      fabricCanvas.add(t);
      fabricCanvas.setActiveObject(t);
    } else if (tool === "rectangle") {
      const r = new Rect({ left: 100, top: 100, fill: "#8B2635", width: 100, height: 100, opacity: 0.7 });
      fabricCanvas.add(r);
      fabricCanvas.setActiveObject(r);
    } else if (tool === "circle") {
      const c = new Circle({ left: 100, top: 100, fill: "#8B2635", radius: 50, opacity: 0.7 });
      fabricCanvas.add(c);
      fabricCanvas.setActiveObject(c);
    }
    fabricCanvas.renderAll();
  };

  const handleDelete = () => {
    if (!fabricCanvas) return;
    const objs = fabricCanvas.getActiveObjects();
    if (objs.length) {
      objs.forEach((o) => fabricCanvas.remove(o));
      fabricCanvas.discardActiveObject();
      fabricCanvas.renderAll();
      toast.success("Elemento eliminado");
    } else {
      toast.error("Selecciona un elemento para eliminar");
    }
  };

  const markPosition = (n: 1 | 2) => {
    setIsMarkingPosition(n);
    setActiveTool("mark-position");
    toast.info(`Haz clic para marcar la posición ${n}`);
  };

  const clearPositions = () => {
    if (!fabricCanvas) return;
    fabricCanvas.getObjects().forEach((o: any) => {
      if (o.name?.startsWith("marker-")) fabricCanvas.remove(o);
    });
    setNumberPositions({ position1: null, position2: null });
    fabricCanvas.renderAll();
    toast.success("Posiciones borradas");
  };

  /* ===== generar ===== */
  const addNumbers = async () => {
    if (!fabricCanvas) return;
    if (!numberPositions.position1 || !numberPositions.position2) {
      toast.error("Debes marcar ambas posiciones primero");
      return;
    }

    const { start, quantity } = numberConfig;
    const padding = 20;
    const gutter = 20;

    const isGen = (o: any) => (o as any).name?.startsWith("raffle-") || (o as any).name?.startsWith("raffle-number-");
    const isMarker = (o: any) => (o as any).name?.startsWith("marker-");

    // limpia sólo lo generado
    fabricCanvas.getObjects().forEach((o) => isGen(o) && fabricCanvas.remove(o));

    // base sin marcadores ni generados
    const baseObjs = fabricCanvas.getObjects().filter((o) => !isMarker(o) && !isGen(o));
    if (!baseObjs.length) {
      toast.error("No hay base para clonar.");
      return;
    }
    setBaseObjects(baseObjs);

    // bounding box base
    let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    baseObjs.forEach((obj: any) => {
      const b = obj.getBoundingRect(true, true);
      minX = Math.min(minX, b.left);
      minY = Math.min(minY, b.top);
      maxX = Math.max(maxX, b.left + b.width);
      maxY = Math.max(maxY, b.top + b.height);
    });
    const baseW = maxX - minX;
    const baseH = maxY - minY;

    /* snapshot de la base (alta, pero estable para preview) */
    const SNAP_MULT = 3;
    const notBase = fabricCanvas.getObjects().filter((o) => !baseObjs.includes(o));
    notBase.forEach((o) => (o.visible = false));
    fabricCanvas.requestRenderAll();

    const baseDataURL = fabricCanvas.toDataURL({
      left: minX, top: minY, width: baseW, height: baseH,
      format: "png", multiplier: SNAP_MULT,
    });

    notBase.forEach((o) => (o.visible = true));
    fabricCanvas.requestRenderAll();

    // guarda para DOCX
    lastSnapshotRef.current = { baseDataURL, minX, minY, baseW, baseH, SNAP_MULT };

    /* preview A4 (pantalla, ~96dpi) — tamaño controlado por slider */
    const a4Width = 794;
    const a4Height = 1123;
    const innerW = a4Width - padding * 2;

    const s = raffleScale;                    // ← la escala viene 100% del slider
    const ticketW = Math.round(baseW * s);
    const ticketH = Math.round(baseH * s);

    // columnas según entren con ese tamaño
    const cols = Math.max(1, Math.floor((innerW + gutter) / (ticketW + gutter)));
    // posiciones
    const positions: { x: number; y: number; page: number }[] = [];
    let x = padding, y = padding, page = 0, col = 0;
    for (let i = 0; i < quantity; i++) {
      if (col === cols) { col = 0; x = padding; y += ticketH + gutter; }
      if (y + ticketH > a4Height - padding) { page++; x = padding; y = padding; }
      positions.push({ x, y: y + page * (a4Height + padding), page });
      x += ticketW + gutter; col++;
    }

    const totalPages = (positions.at(-1)?.page ?? 0) + 1;
    const canvasHeight = totalPages * a4Height + (totalPages - 1) * padding;

    fabricCanvas.setDimensions({ width: a4Width, height: canvasHeight });
    (fabricCanvas as any).backgroundColor = "#ffffff";

    // pegar tickets (imagen snapshot + números arriba)
    for (let i = 0; i < quantity; i++) {
      const { x: offsetX, y: offsetY } = positions[i];

      const img = await FabricImage.fromURL(baseDataURL);
      img.set({
        left: offsetX,
        top: offsetY,
        originX: "left",
        originY: "top",
        selectable: false,
        evented: false,
        scaleX: s / SNAP_MULT,
        scaleY: s / SNAP_MULT,
        name: `raffle-${i}-base`,
      });
      fabricCanvas.add(img);

      // números (escala coherente con el slider)
      const fontSizeBase = 24;
      const commonText = {
        fontSize: fontSizeBase * s,
        fontFamily: "Arial",
        fontWeight: "bold" as const,
        selectable: false,
        evented: false,
        stroke: "#ffffff",
        strokeWidth: 2 * s,
        paintFirst: "stroke" as const,
      };

      const t1 = new Textbox(String(numberConfig.start + i), {
      ...commonText,
      fill: numberConfig.color1, // 👈 color pos1
      left: offsetX + (numberPositions.position1!.x - minX) * s,
      top:  offsetY + (numberPositions.position1!.y - minY) * s,
      textAlign: numberPositions.position1!.align as any,
      name: `raffle-number-${i}-p1`,
    });

    const t2 = new Textbox(String(numberConfig.start + i), {
      ...commonText,
      fill: numberConfig.color2, // 👈 color pos2
      left: offsetX + (numberPositions.position2!.x - minX) * s,
      top:  offsetY + (numberPositions.position2!.y - minY) * s,
      textAlign: numberPositions.position2!.align as any,
      name: `raffle-number-${i}-p2`,
    });


      fabricCanvas.add(t1);
      fabricCanvas.add(t2);
    }

    // eliminar base original del lienzo
    baseObjs.forEach((o) => fabricCanvas.remove(o));

    fabricCanvas.requestRenderAll();
    toast.success(`${quantity} rifas generadas en ${totalPages} hoja${totalPages > 1 ? "s" : ""}`);
  };

  /* ===== export PNG del preview ===== */
  const handleExport = () => {
    if (!fabricCanvas) return;
    const url = fabricCanvas.toDataURL({ format: "png", quality: 1, multiplier: 1 });
    const a = document.createElement("a");
    a.download = `rifas_${Date.now()}.png`;
    a.href = url;
    a.click();
    toast.success("PNG exportado");
  };

  /* ===== export DOCX en alta — optimizado memoria/CPU ===== */
  /* ===== export DOCX en alta — FIX v8 (no mutar children), v7 push, con logs ===== */
  const exportDocx = async () => {
    const EXPORT_DPI = 250;
    const USE_JPEG = false;
    const JPEG_QUALITY = 0.9;
    const YIELD_EVERY = 8;

    await new Promise((r) => setTimeout(r, 0));

    const run = async () => {
      const snap = lastSnapshotRef.current;
      if (!snap) throw new Error("Primero genera las rifas (botón 'Generar').");

      const { baseDataURL, minX, minY, baseW, baseH, SNAP_MULT } = snap;
      const { start, quantity, color1, color2 } = numberConfig;

      // ---- medidas página ----
      // ---- medidas página ----
      const PAGE_W_MM = 210, PAGE_H_MM = 297;
      const MARGIN_MM = PREVIEW_PADDING_PX * PX_TO_MM; // 20px → mm
      const GUTTER_MM = PREVIEW_GUTTER_PX  * PX_TO_MM; // 20px → mm
      const mmToTwipLocal = (mm: number) => Math.round((mm / 25.4) * 1440);
      const MM_PER_PX_LOCAL = 25.4 / 96;

      // ---- ticket (mm -> px a DPI de export) ----
      // ticket (mm -> px a DPI de export)
      const ticketWmm = baseW * MM_PER_PX_LOCAL * raffleScale;
      const ticketHmm = baseH * MM_PER_PX_LOCAL * raffleScale;

      // bitmap de alta (render)
      const imgWpx = Math.max(1, Math.round((ticketWmm / 25.4) * EXPORT_DPI));
      const imgHpx = Math.max(1, Math.round((ticketHmm / 25.4) * EXPORT_DPI));

      // ⬇️ tamaño físico (layout) a 96 dpi — ESTOS se usan al insertar en DOCX
      const layoutWpx = Math.max(1, Math.round((ticketWmm / 25.4) * 96));
      const layoutHpx = Math.max(1, Math.round((ticketHmm / 25.4) * 96));

      // ancho de celda (twips) igual al ancho del ticket
      const cellWtw = mmToTwipLocal(ticketWmm);

      // columnas
      const innerWmm = PAGE_W_MM - MARGIN_MM * 2;
      const cols = Math.max(1, Math.floor((innerWmm + GUTTER_MM) / (ticketWmm + GUTTER_MM)));
      const columnWidthsTwips = Array.from({ length: cols }, () => cellWtw);

      // ---- offscreen único ----
      const offEl = document.createElement("canvas");
      offEl.width = imgWpx;
      offEl.height = imgHpx;
      const off = new FabricCanvas(offEl, {
        width: imgWpx, height: imgHpx, backgroundColor: "#ffffff", enableRetinaScaling: false,
      });

      const baseImg = await FabricImage.fromURL(baseDataURL);
      const sX = imgWpx / (baseW * SNAP_MULT);
      const sY = imgHpx / (baseH * SNAP_MULT);
      baseImg.set({ left: 0, top: 0, originX: "left", originY: "top", selectable: false, evented: false, scaleX: sX, scaleY: sY });
      off.add(baseImg);

      const fontScale = sX;
      const common = {
        fontSize: 24 * SNAP_MULT * fontScale,
        fontFamily: "Arial",
        fontWeight: "bold" as const,
        selectable: false,
        evented: false,
        stroke: "#ffffff",
        strokeWidth: 2 * SNAP_MULT * fontScale,
        paintFirst: "stroke" as const,
        originX: "left" as const,
        originY: "top" as const,
      };
      const t1 = new Textbox("0", {
        ...common,
        fill: color1, // 👈 color pos1
        left: (numberPositions.position1!.x - minX) * SNAP_MULT * sX,
        top:  (numberPositions.position1!.y - minY) * SNAP_MULT * sY,
        textAlign: numberPositions.position1!.align as any,
        width: imgWpx,
      });

      const t2 = new Textbox("0", {
        ...common,
        fill: color2, // 👈 color pos2
        left: (numberPositions.position2!.x - minX) * SNAP_MULT * sX,
        top:  (numberPositions.position2!.y - minY) * SNAP_MULT * sY,
        textAlign: numberPositions.position2!.align as any,
        width: imgWpx,
      });
      off.add(t1); off.add(t2);

      const dataURLtoUint8ArrayLocal = (dataURL: string) => {
        const base64 = dataURL.split(",")[1];
        const bin = atob(base64);
        const bytes = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
        return bytes;
      };

      const pageProps = {
        page: {
          size: { width: mmToTwipLocal(PAGE_W_MM), height: mmToTwipLocal(PAGE_H_MM) },
          margin: {
            top: mmToTwipLocal(MARGIN_MM), bottom: mmToTwipLocal(MARGIN_MM),
            left: mmToTwipLocal(MARGIN_MM), right: mmToTwipLocal(MARGIN_MM),
          },
        },
      };

      // helper: render número -> bytes
      const renderBytes = (num: number) => {
        t1.set({ text: String(num) });
        t2.set({ text: String(num) });
        off.requestRenderAll();
        const exportOpts: any = USE_JPEG ? { format: "jpeg", quality: JPEG_QUALITY, multiplier: 1 } : { format: "png", multiplier: 1 };
        const dataUrl = off.toDataURL(exportOpts);
        return dataURLtoUint8ArrayLocal(dataUrl);
      };

      if (DOCX_IS_V8) {
        // ---------- v8 ----------
        const children: any[] = [ new DX.Paragraph({ text: "Prueba de contenido (texto)" }) ];


        // 2) tabla
        const rows: any[] = [];
        for (let i = 0; i < quantity; i += cols) {
          const cells: any[] = [];
          for (let c = 0; c < cols; c++) {
            const idx = i + c;
            if (idx >= quantity) {
              cells.push(makeTableCell([ new DX.Paragraph("") ], cellWtw));
              continue;
            }
            const bytes = renderBytes(start + idx);
            cells.push(
              makeTableCell(
                [ makeParagraph([ makeImageRun(null, bytes, layoutWpx, layoutHpx) ], alignType.CENTER) ],
                cellWtw
              )
            );
          }
          rows.push(new DX.TableRow({ children: cells }));
          if (((i / cols) | 0) % YIELD_EVERY === 0) await new Promise((r) => setTimeout(r, 0));
        }

        children.push(makeTable(rows, columnWidthsTwips));

        const doc = new DX.Document({ sections: [{ properties: pageProps, children }] });
        const blob = await DX.Packer.toBlob(doc);
        saveAs(blob, `rifas_${Date.now()}.docx`);
      } else {
        // ---------- v7 ----------
        const doc = new DX.Document({ sections: [{ properties: pageProps, children: [] }] });
        // @ts-ignore
        const sectChildren = doc.Sections[0].children as any[];

        sectChildren.push(new DX.Paragraph({ text: "Prueba de contenido (texto)" }));


        // 2) tabla
        const rows: any[] = [];
        for (let i = 0; i < quantity; i += cols) {
          const cells: any[] = [];
          for (let c = 0; c < cols; c++) {
            const idx = i + c;
            if (idx >= quantity) {
              cells.push(makeTableCell([ new DX.Paragraph("") ], cellWtw));
              continue;
            }
            const bytes = renderBytes(start + idx);
            const img = makeImageRun(doc, bytes, layoutWpx, layoutHpx);
            cells.push(
              makeTableCell([ makeParagraph([img], alignType.CENTER) ], cellWtw)
            );
          }
          rows.push(new DX.TableRow({ children: cells }));
          if (((i / cols) | 0) % YIELD_EVERY === 0) await new Promise((r) => setTimeout(r, 0));
        }

        sectChildren.push(makeTable(rows, columnWidthsTwips));

        const blob = await DX.Packer.toBlob(doc);
        saveAs(blob, `rifas_${Date.now()}.docx`);
      }

      off.dispose(); // limpiar offscreen
    };

    await (toast as any).promise(run(), {
      loading: "Generando DOCX en alta…",
      success: "DOCX generado ✅",
      error: (e: any) => `No se pudo generar el DOCX: ${e?.message || e}`,
    });
  };


  return (
    <div className="min-h-screen bg-gradient-to-br from-background to-secondary p-6">
      <div className="max-w-7xl mx-auto">
        <div className="flex items-center justify-between mb-6 gap-2 flex-wrap">
          <Button variant="outline" onClick={onBack}>← Volver</Button>
          <h1 className="text-3xl font-bold text-primary">Editor de Rifas</h1>
          <div className="flex gap-2">
            <Button onClick={handleExport} className="gap-2"><Download className="h-4 w-4" /> PNG</Button>
            <Button variant="outline" onClick={exportDocx} className="gap-2"><Download className="h-4 w-4" /> DOCX (alta)</Button>
          </div>
        </div>

        <div className="grid grid-cols-1 lg:grid-cols-4 gap-6">
          <Card className="p-4 space-y-4 h-fit">
            <div>
              <h3 className="font-semibold mb-3 flex items-center gap-2"><MapPin className="h-4 w-4" /> Posiciones de Números</h3>
              <div className="space-y-2">
                <div>
                  <Button variant={isMarkingPosition === 1 ? "default" : "outline"} className="w-full justify-start gap-2" onClick={() => markPosition(1)}>
                    <MapPin className="h-4 w-4" /> Marcar Posición 1 (Talón)
                  </Button>
                  {numberPositions.position1 && (
                    <div className="mt-2 space-x-1">
                      <Button size="sm" variant={numberPositions.position1.align === "left" ? "default" : "outline"} onClick={() => setNumberPositions(p => ({ ...p, position1: p.position1 ? { ...p.position1, align: "left" } : null }))}>Izq</Button>
                      <Button size="sm" variant={numberPositions.position1.align === "center" ? "default" : "outline"} onClick={() => setNumberPositions(p => ({ ...p, position1: p.position1 ? { ...p.position1, align: "center" } : null }))}>Centro</Button>
                      <Button size="sm" variant={numberPositions.position1.align === "right" ? "default" : "outline"} onClick={() => setNumberPositions(p => ({ ...p, position1: p.position1 ? { ...p.position1, align: "right" } : null }))}>Der</Button>
                    </div>
                  )}
                </div>
                <div>
                  <Button variant={isMarkingPosition === 2 ? "default" : "outline"} className="w-full justify-start gap-2" onClick={() => markPosition(2)}>
                    <MapPin className="h-4 w-4" /> Marcar Posición 2 (Boleto)
                  </Button>
                  {numberPositions.position2 && (
                    <div className="mt-2 space-x-1">
                      <Button size="sm" variant={numberPositions.position2.align === "left" ? "default" : "outline"} onClick={() => setNumberPositions(p => ({ ...p, position2: p.position2 ? { ...p.position2, align: "left" } : null }))}>Izq</Button>
                      <Button size="sm" variant={numberPositions.position2.align === "center" ? "default" : "outline"} onClick={() => setNumberPositions(p => ({ ...p, position2: p.position2 ? { ...p.position2, align: "center" } : null }))}>Centro</Button>
                      <Button size="sm" variant={numberPositions.position2.align === "right" ? "default" : "outline"} onClick={() => setNumberPositions(p => ({ ...p, position2: p.position2 ? { ...p.position2, align: "right" } : null }))}>Der</Button>
                    </div>
                  )}
                </div>
                <Button variant="outline" className="w-full justify-start gap-2" onClick={clearPositions} disabled={!numberPositions.position1 && !numberPositions.position2}>
                  <Trash2 className="h-4 w-4" /> Borrar Posiciones
                </Button>
              </div>
              {numberPositions.position1 && numberPositions.position2 && <div className="mt-2 p-2 bg-primary/10 rounded text-xs text-primary">✓ Ambas posiciones marcadas</div>}
            </div>

            <Separator />

            <div>
              <h3 className="font-semibold mb-3 flex items-center gap-2"><ImageIcon className="h-4 w-4" /> Herramientas</h3>
              <div className="space-y-2">
                <Button variant={activeTool === "text" ? "default" : "outline"} className="w-full justify-start gap-2" onClick={() => handleToolClick("text")}><Type className="h-4 w-4" /> Agregar Texto</Button>
                <Button variant={activeTool === "rectangle" ? "default" : "outline"} className="w-full justify-start gap-2" onClick={() => handleToolClick("rectangle")}><Square className="h-4 w-4" /> Rectángulo</Button>
                <Button variant={activeTool === "circle" ? "default" : "outline"} className="w-full justify-start gap-2" onClick={() => handleToolClick("circle")}><CircleIcon className="h-4 w-4" /> Círculo</Button>
                <Button variant="destructive" className="w-full justify-start gap-2" onClick={handleDelete}><Trash2 className="h-4 w-4" /> Eliminar</Button>
              </div>
            </div>

            <Separator />

            <div>
              <h3 className="font-semibold mb-3 flex items-center gap-2"><Hash className="h-4 w-4" /> Numeración</h3>
              <div className="space-y-3">
                <div>
                  <Label htmlFor="start">Número Inicial</Label>
                  <Input id="start" type="number" value={numberConfig.start} onChange={(e) => setNumberConfig({ ...numberConfig, start: parseInt(e.target.value) || 1 })} />
                </div>
                <div>
                  <Label htmlFor="quantity">Cantidad</Label>
                  <Input id="quantity" type="number" value={numberConfig.quantity} onChange={(e) => setNumberConfig({ ...numberConfig, quantity: parseInt(e.target.value) || 1 })} />
                </div>
                <div>
                  <Label htmlFor="color1">Color Posición 1 (Talón)</Label>
                  <Input
                    id="color1"
                    type="color"
                    value={numberConfig.color1}
                    onChange={(e) =>
                      setNumberConfig((cfg) => ({ ...cfg, color1: e.target.value }))
                    }
                  />
                </div>

                <div>
                  <Label htmlFor="color2">Color Posición 2 (Boleto)</Label>
                  <Input
                    id="color2"
                    type="color"
                    value={numberConfig.color2}
                    onChange={(e) =>
                      setNumberConfig((cfg) => ({ ...cfg, color2: e.target.value }))
                    }
                  />
                </div>
                <div>
                  <Label htmlFor="scale">Tamaño de Rifas: {Math.round(raffleScale * 100)}%</Label>
                  <Slider
                    id="scale"
                    min={0.3}
                    max={2}
                    step={0.1}
                    value={[raffleScale]}
                    onValueChange={(v) => {
                      setRaffleScale(v[0]);
                      if (lastSnapshotRef.current) addNumbers(); // 👈 ya no dependemos de baseObjects
                    }}
                    className="mt-2"
                  />
                </div>
                <Button onClick={addNumbers} className="w-full">Generar Rifas en Hojas A4</Button>
              </div>
            </div>
          </Card>

          <div className="lg:col-span-3">
            <Card className="p-6 shadow-xl">
              <div className="flex justify-center">
                <canvas ref={canvasRef} className="border border-border rounded-lg shadow-md" />
              </div>
            </Card>
          </div>
        </div>
      </div>
    </div>
  );
};
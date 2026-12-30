"use client";

import { memo, useMemo, useState } from "react";
import {
  defineXlsxPlugin, EditorToolbar, ToolbarCommandButton, ToolbarGroup, useXlsxCommandState, XlsxEditor, type XlsxAsyncEditorApi,
} from "@betteroffice/xlsx-react";
import type { Room } from "./room";
import type { Side } from "./collaboration";
import styles from "./hero.module.css";

function cursor(room: Room, side: Side) {
  return defineXlsxPlugin({
    id: `daybreak-${side}`,
    createState: () => null,
    initialize(context) {
      room.select[side] = async (sheetId, expectVersion, row) => {
        let selected = false;
        await context.run(async ({ navigation }) => {
          const cell = { row, col: 1 };
          const result = await navigation.selectCells(
            { sheetId, selection: { anchor: cell, focus: cell } },
            { expectVersion },
          );
          selected = result.ok;
        });
        return selected;
      };
      context.onCleanup(() => { delete room.select[side]; });
    },
  });
}

function Tools() {
  const review = useXlsxCommandState("proposalsPanel");
  return (
    <EditorToolbar mode="commands">
      <div className={styles.tools}>
        <ToolbarGroup label="History">
          <ToolbarCommandButton id="undo">Undo</ToolbarCommandButton>
          <ToolbarCommandButton id="redo">Redo</ToolbarCommandButton>
        </ToolbarGroup>
        {(review.active || !!review.value) && (
          <ToolbarCommandButton id="proposalsPanel" label={review.active ? "Close review" : "Review proposals"}>
            {review.active ? "Close" : "Review"}
          </ToolbarCommandButton>
        )}
        <div className={styles.format}>
          <ToolbarGroup label="Cell format">
            <ToolbarCommandButton id="bold"><b>B</b></ToolbarCommandButton>
            <ToolbarCommandButton id="decimalPlaces" label=".0 Fewer decimal places" args={{ direction: "decrease" }}>.0</ToolbarCommandButton>
            <ToolbarCommandButton id="decimalPlaces" label=".00 More decimal places" args={{ direction: "increase" }}>.00</ToolbarCommandButton>
          </ToolbarGroup>
        </div>
        <EditorToolbar.FormulaBar style={{ minWidth: 0 }} />
      </div>
    </EditorToolbar>
  );
}

type Props = { room: Room; file: Uint8Array; width: number; miraAction?: string };

const Sheet = memo(function Sheet({ room, file, width, side }: Props & { side: Side }) {
  const yours = side === "you";
  const [zoom] = useState(() => Math.min(1.15, (width - 46) / 463));
  const plugins = useMemo(() => [cursor(room, side)], [room, side]);
  return (
    <div className="editor-frame min-h-0 overflow-hidden">
      <XlsxEditor
        file={file}
        fileName="Daybreak Coffee.xlsx"
        fontSource={{ bundled: { packs: ["latin", "intl"] } }}
        style={{ height: "100%" }}
        initialZoom={zoom}
        showSheetHeaders
        toolbar={<Tools />}
        plugins={plugins}
        collaboration={room.peers[side]}
        onReady={(api: XlsxAsyncEditorApi) => room.open(side, api)}
        onDocumentChange={yours ? room.changed : undefined}
        onError={room.error}
      />
    </div>
  );
});

function Pane({ room, file, width, side, miraAction }: Props & { side: Side }) {
  const yours = side === "you";
  const takeSheet = () => room.takeSheet(side);
  return (
    <section
      className={styles.pane}
      aria-label={yours ? "Your spreadsheet editor" : "Mira’s spreadsheet editor"}
      onPointerDownCapture={takeSheet}
      onKeyDownCapture={takeSheet}
      onBeforeInputCapture={takeSheet}
      onPasteCapture={takeSheet}
    >
      <div className={styles.name}>
        <strong>{yours ? "You" : "Mira, a script"}</strong>
        <span>{yours ? "Daybreak Coffee.xlsx" : `· ${miraAction ?? "sharing your workbook"}`}</span>
      </div>
      <Sheet room={room} file={file} width={width} side={side} />
    </section>
  );
}

export default memo(function Editors(props: Props) {
  const other = useMemo(() => props.file.slice(), [props.file]);
  return (
    <>
      <Pane {...props} side="you" />
      <Pane {...props} side="mira" file={other} />
    </>
  );
});

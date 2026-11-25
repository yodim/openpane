import * as React from "react";
import { Button, Card, CardHeader, Text, makeStyles, tokens } from "@fluentui/react-components";
import type { ToolPreview } from "../../tools/common";

const useStyles = makeStyles({
  card: { borderLeft: `3px solid ${tokens.colorPaletteMarigoldBorder2}` },
  label: { color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200 },
  content: {
    margin: 0,
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
    maxHeight: "200px",
    overflowY: "auto",
    fontFamily: tokens.fontFamilyMonospace,
    fontSize: tokens.fontSizeBase200,
    backgroundColor: tokens.colorNeutralBackground3,
    padding: tokens.spacingHorizontalS,
    borderRadius: tokens.borderRadiusMedium,
  },
  actions: { display: "flex", gap: tokens.spacingHorizontalS },
});

export interface ConfirmationCardProps {
  preview: ToolPreview;
  onAccept: () => void;
  onReject: () => void;
}

/** Shows what a write action will change and where, and waits for the user's decision. */
export function ConfirmationCard({ preview, onAccept, onReject }: ConfirmationCardProps) {
  const styles = useStyles();
  return (
    <Card className={styles.card} role="alertdialog" aria-label={`Confirm: ${preview.action}`}>
      <CardHeader header={<Text weight="semibold">{preview.action}?</Text>} />
      <div>
        <div className={styles.label}>Where</div>
        <Text>{preview.target}</Text>
      </div>
      <div>
        <div className={styles.label}>New content</div>
        <pre className={styles.content}>{preview.content}</pre>
      </div>
      {preview.note ? <Text size={200}>{preview.note}</Text> : null}
      <div className={styles.actions}>
        <Button appearance="primary" onClick={onAccept}>
          Apply
        </Button>
        <Button onClick={onReject}>Reject</Button>
      </div>
    </Card>
  );
}

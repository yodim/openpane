import * as React from "react";
import { Button, Card, CardHeader, Text, makeStyles, tokens } from "@fluentui/react-components";
import type { ToolPreview } from "../../tools/common";

const useStyles = makeStyles({
  card: { borderLeft: `3px solid ${tokens.colorPaletteMarigoldBorder2}` },
  change: { display: "flex", flexDirection: "column", gap: tokens.spacingVerticalXS },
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
  previews: ToolPreview[];
  onAccept: () => void;
  onReject: () => void;
}

/**
 * Shows the changes the model proposes, what and where, and waits for one decision. Accepting also
 * approves the changes that follow in the same request (manual approval mode).
 */
export function ConfirmationCard({ previews, onAccept, onReject }: ConfirmationCardProps) {
  const styles = useStyles();
  const single = previews.length === 1;
  const title = single ? `${previews[0].action}?` : `Apply ${previews.length} changes?`;
  return (
    <Card className={styles.card} role="alertdialog" aria-label={`Confirm: ${title}`}>
      <CardHeader header={<Text weight="semibold">{title}</Text>} />
      {previews.map((preview, index) => (
        <div key={index} className={styles.change}>
          {single ? null : (
            <Text weight="semibold" size={200}>
              {index + 1}. {preview.action}
            </Text>
          )}
          <div>
            <div className={styles.label}>Where</div>
            <Text>{preview.target}</Text>
          </div>
          {preview.current !== undefined ? (
            <div>
              <div className={styles.label}>
                {preview.content === "" ? "Removed content" : "Current content"}
              </div>
              <pre className={styles.content}>{preview.current}</pre>
            </div>
          ) : null}
          {preview.content !== "" || preview.current === undefined ? (
            <div>
              <div className={styles.label}>New content</div>
              <pre className={styles.content}>{preview.content}</pre>
            </div>
          ) : null}
          {preview.note ? <Text size={200}>{preview.note}</Text> : null}
        </div>
      ))}
      <Text size={200}>
        If you apply, further changes for this request are made without asking again.
      </Text>
      <div className={styles.actions}>
        <Button appearance="primary" onClick={onAccept}>
          {single ? "Apply" : "Apply all"}
        </Button>
        <Button onClick={onReject}>Reject</Button>
      </div>
    </Card>
  );
}

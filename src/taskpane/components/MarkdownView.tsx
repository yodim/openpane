import * as React from "react";
import Markdown from "react-markdown";
import { makeStyles, tokens } from "@fluentui/react-components";

const useStyles = makeStyles({
  root: {
    overflowWrap: "anywhere",
    "& p": { marginTop: "0", marginBottom: tokens.spacingVerticalS },
    "& pre": {
      backgroundColor: tokens.colorNeutralBackground3,
      padding: tokens.spacingHorizontalS,
      borderRadius: tokens.borderRadiusMedium,
      overflowX: "auto",
    },
    "& code": { fontFamily: tokens.fontFamilyMonospace, fontSize: tokens.fontSizeBase200 },
    "& table": { borderCollapse: "collapse" },
    "& th, & td": { border: `1px solid ${tokens.colorNeutralStroke2}`, padding: "2px 6px" },
  },
});

/** Renders model output as Markdown. Raw HTML in the text is dropped, never rendered. */
export function MarkdownView({ text }: { text: string }) {
  const styles = useStyles();
  return (
    <div className={styles.root}>
      <Markdown
        skipHtml
        components={{
          // eslint-disable-next-line @typescript-eslint/no-unused-vars
          a: ({ node, ...props }) => <a {...props} target="_blank" rel="noopener noreferrer" />,
        }}
      >
        {text}
      </Markdown>
    </div>
  );
}

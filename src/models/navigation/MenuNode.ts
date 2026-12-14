/**
 * Site menu of the header (Figma "Mega menu" 9:317): the SharePoint top navigation (Site settings >
 * Navigation / Top link bar, or "Edit" in the header of a communication site). First level = the
 * categories of the bar, second level = the links of each column.
 */
export interface IMenuNode {
  title: string;
  /** Empty when the node is only a heading (no link). */
  url: string;
  children: IMenuNode[];
}

/** URLs SharePoint stores for nodes that are only a heading. */
const NO_LINK: RegExp = /^(#|javascript:|https?:\/\/linkless\.header\/?)/i;

/**
 * Maps the nodes of /_api/web/Navigation/TopNavigationBar (with Children expanded, odata=nometadata)
 * to menu nodes: titles trimmed, nodes without title dropped, heading-only URLs made empty.
 */
export function toMenuNodes(rows: any[]): IMenuNode[] { // tslint:disable-line:no-any
  return (rows || [])
    .filter((row: any) => row && (row.Title || '').trim()) // tslint:disable-line:no-any
    .map((row: any): IMenuNode => { // tslint:disable-line:no-any
      const url: string = (row.Url || '').trim();
      const children: any = row.Children; // tslint:disable-line:no-any
      return {
        title: row.Title.trim(),
        url: NO_LINK.test(url) ? '' : url,
        children: toMenuNodes(children && children.results ? children.results : children)
      };
    });
}

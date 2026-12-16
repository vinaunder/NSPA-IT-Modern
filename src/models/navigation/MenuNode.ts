/**
 * Site menu of the header (Figma "Mega menu" 9:317): the SharePoint global navigation of the root site of
 * the site collection (Site settings > Navigation > Global Navigation, structural or managed). First level
 * = the categories of the bar, second level = the links of each column.
 */
export interface IMenuNode {
  title: string;
  /** Empty when the node is only a heading (no link). */
  url: string;
  children: IMenuNode[];
}

/** URLs SharePoint stores for nodes that are only a heading. */
const NO_LINK: RegExp = /^(#|javascript:|https?:\/\/linkless\.header\/?)/i;

/** Plain array of an odata=nometadata collection (also accepts the verbose { results } shape). */
function list(value: any): any[] { // tslint:disable-line:no-any
  return value && value.results ? value.results : (value || []);
}

/**
 * Maps navigation nodes to menu nodes. Accepts both REST shapes:
 * - /_api/navigation/MenuState (global navigation): Title, SimpleUrl, IsHidden, Nodes
 * - /_api/web/Navigation/TopNavigationBar?$expand=Children (top link bar): Title, Url, Children
 * Titles are trimmed; hidden nodes and nodes without title are dropped; heading-only URLs become empty.
 */
export function toMenuNodes(rows: any): IMenuNode[] { // tslint:disable-line:no-any
  return list(rows)
    .filter((row: any) => row && !row.IsHidden && (row.Title || '').trim()) // tslint:disable-line:no-any
    .map((row: any): IMenuNode => { // tslint:disable-line:no-any
      const url: string = (row.SimpleUrl || row.Url || '').trim();
      return {
        title: row.Title.trim(),
        url: NO_LINK.test(url) ? '' : url,
        children: toMenuNodes(row.Nodes || row.Children)
      };
    });
}

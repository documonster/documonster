import { ListXform } from "@excel/xlsx/xform/list-xform";
import { PageBreaksXform } from "@excel/xlsx/xform/sheet/page-breaks-xform";
import type { PageBreakModel } from "@excel/xlsx/xform/sheet/page-breaks-xform";
import type { XmlSink } from "@xml/types";

/**
 * Xform for row page breaks (rowBreaks element in worksheet XML)
 * Used to define manual page breaks between rows when printing.
 */
class RowBreaksXform extends ListXform<PageBreakModel> {
  constructor() {
    super({
      tag: "rowBreaks",
      count: true,
      childXform: new PageBreaksXform()
    });
  }

  // Override to add manualBreakCount attribute required by Excel: the breaks a person placed (`man`), which is not
  // every break — an automatic one (`man` absent or false) is Excel's own pagination.
  render(xmlStream: XmlSink, model?: PageBreakModel[]): void {
    if (model && model.length) {
      xmlStream.openNode(this.tag, this.$);
      xmlStream.addAttribute(this.$count, model.length);
      xmlStream.addAttribute("manualBreakCount", model.filter(entry => entry.man === 1).length);

      const { childXform } = this;
      for (const childModel of model) {
        childXform.render(xmlStream, childModel);
      }
      xmlStream.closeNode();
    }
  }
}

export { RowBreaksXform };

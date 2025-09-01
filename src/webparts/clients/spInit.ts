import { sp } from "@pnp/sp/presets/all";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import { WebPartContext } from "@microsoft/sp-webpart-base";

/**
 * Initialise PnPJS sp avec le contexte SPFx
 */
export const initSP = (context: WebPartContext): void => {
  sp.setup({
    spfxContext: context // ✅ Très important
  });
};

export { sp };

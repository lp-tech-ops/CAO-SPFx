import { spfi, SPFI } from "@pnp/sp";
import { SPFx } from "@pnp/sp/presets/all";

let _sp: SPFI | null = null;
export const setupSP = (context:any) => {
  _sp = spfi().using(SPFx(context));
};
export const getSP = (): SPFI => {
  if (!_sp) throw new Error('SP not initialized. Call setupSP(context) in your web part.');
  return _sp;
};

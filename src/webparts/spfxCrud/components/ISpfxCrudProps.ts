import { WebPartContext } from "@microsoft/sp-webpart-base";
export interface ISpfxCrudProps {
  context: WebPartContext;
}
export interface ISpfxCrudState {
  items: any[];
}

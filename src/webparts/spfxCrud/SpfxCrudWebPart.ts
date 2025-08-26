import * as React from "react";
import * as ReactDom from "react-dom";
import { BaseClientSideWebPart } from "@microsoft/sp-webpart-base";
import SpfxCrud from "./components/SpfxCrud";
import { ISpfxCrudProps } from "./components/ISpfxCrudProps";

export default class SpfxCrudWebPart extends BaseClientSideWebPart<ISpfxCrudProps> {
  public render(): void {
    const element: React.ReactElement<ISpfxCrudProps> = React.createElement(
      SpfxCrud,
      {
        context: this.context,
      }
    );

    ReactDom.render(element, this.domElement);
  }
}

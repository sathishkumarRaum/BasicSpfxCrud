import * as React from "react";
import type { ISpfxCrudProps, ISpfxCrudState } from "./ISpfxCrudProps";
import { SPHttpClient, SPHttpClientResponse } from "@microsoft/sp-http";

export default class SpfxCrud extends React.Component<
  ISpfxCrudProps,
  ISpfxCrudState
> {
  private listname = "Basic%20Information";

  public componentDidMount(): void {
    this.getlistitems();
  }

  constructor(props: ISpfxCrudProps) {
    super(props);
    this.state = { items: [] };
  }

  public async getlistitems(): Promise<void> {
    const siteurl = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${this.listname}')/items`;
    const response: SPHttpClientResponse =
      await this.props.context.spHttpClient.get(
        siteurl,
        SPHttpClient.configurations.v1
      );
    const data = await response.json();
    this.setState({ items: data.value });
  }

  public async createlistitem(): Promise<void> {
    const siteurl = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${this.listname}')/items`;
    const response = await this.props.context.spHttpClient.post(
      siteurl,
      SPHttpClient.configurations.v1,
      {
        headers: {
          Accept: "application/json;odata=nometadata",
          "content-type": "application/json;odata=nometadata",
        },
        body: JSON.stringify({ Title: "Sathish Kumar Ramasamy", Age: 25 }),
      }
    );
    if (response.ok) {
      const result = await response.json();
      console.log("Created:", result);
    }
    this.getlistitems();
  }

  public async updatelistitems(id: number): Promise<void> {
    const siteurl = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${this.listname}')/items(${id})`;
    await this.props.context.spHttpClient
      .post(siteurl, SPHttpClient.configurations.v1, {
        headers: {
          Accept: "application/json;odata=nometadata",
          "Content-Type": "application/json;odata=nometadata",
          "IF-MATCH": "*",
          "X-HTTP-Method": "MERGE",
        },
        body: JSON.stringify({
          Title: "Sathish Kumar Ramasamy",
          Age: 25,
          Status: "55",
        }),
      })
      .then(async (res) => {
        if (res.ok) {
          console.log("Updated ...");
        }
      })
      .catch((err) => {
        console.log("Update Failed", err);
      });

    this.getlistitems();
  }

  public async deletelistitems(id: number): Promise<void> {
    const siteurl = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('${this.listname}')/items(${id})`;
    await this.props.context.spHttpClient
      .post(siteurl, SPHttpClient.configurations.v1, {
        headers: {
          Accept: "application/json;odata=nometadata",
          "IF-MATCH": "*",
          "X-HTTP-Method": "DELETE",
        },
      })
      .then((res) => {
        if (res.ok) {
          console.log("Deleted ...");
        }
      })
      .catch(() => {
        console.log("Delete Failed");
      });
    this.getlistitems();
  }

  public render(): React.ReactElement<ISpfxCrudProps> {
    return (
      <div>
        <h3>SPFX Crud Demo</h3>
        <button onClick={() => this.createlistitem()}>Create</button>
        <ul>
          {this.state.items.map((item) => (
            <li key={item.Id}>
              {item.Title} -{item.Age}
              <button onClick={() => this.updatelistitems(item.Id)}>
                Update
              </button>
              <button onClick={() => this.deletelistitems(item.Id)}>
                Delete
              </button>
            </li>
          ))}
        </ul>
      </div>
    );
  }
}

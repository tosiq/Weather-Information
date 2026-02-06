import * as React from "react";
import { IWeatherInformationProps } from "./IWeatherInformationProps";
import { spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/site-users/web";
import "./style.css"

interface IWeatherItem {
  Id: number;
  Title: string;
  Link?: string;
  Order0: number; // internal name
  IsActive: boolean;
  BusinessUnit?: any; // lookup column can be single or multi
  Description: string;
  AttachmentFiles?: { ServerRelativeUrl: string }[];
}

interface IWeatherInformationState {
  items: IWeatherItem[];
  loading: boolean;
}

export default class WeatherInformation extends React.Component<
  IWeatherInformationProps,
  IWeatherInformationState
> {
  private sp: ReturnType<typeof spfi>;

  constructor(props: IWeatherInformationProps) {
    super(props);

    this.state = {
      items: [],
      loading: true,
    };

    // ✅ Always fetch from Admin site
    const siteUrl = "https://advancyatechnologies.sharepoint.com/sites/Sprint/Admin";
    this.sp = spfi(siteUrl).using(SPFx(this.props.context));
  }

  public async componentDidMount(): Promise<void> {
    await this.loadWeatherItems();
  }

  private async loadWeatherItems(): Promise<void> {
    try {
      const listItems: IWeatherItem[] = await this.sp.web.lists
        .getByTitle("Weather & Other Information")
        .items
        .select(
          "Id",
          "Title",
          "Link",
          "Order0",
          "IsActive",
          "Description",
          "BusinessUnit/Title",
          "AttachmentFiles/ServerRelativeUrl"
        )
        .expand("BusinessUnit", "AttachmentFiles")();

      const activeItems = listItems
        .filter((item) => item.IsActive)
        .sort((a, b) => a.Order0 - b.Order0);

      this.setState({
        items: activeItems,
        loading: false,
      });
    } catch (error) {
      console.error("Error fetching list items:", error);
      this.setState({ loading: false });
    }
  }

  public render(): React.ReactElement<IWeatherInformationProps> {
    const { items, loading } = this.state;

    if (loading) {
      return <div>Loading weather & information...</div>;
    }

    return (
      <section className="pink-gr1 py-51 mt-51">
        <div className="container px-5">
          <div className="row row-cols-lg-3 row-cols-1 gy-4 gx-5">
            {items.map((item) => {
              // ✅ Debug log
              console.log("Item:", {
                Title: item.Title,
                Link: item.Link,
                BusinessUnit: item.BusinessUnit,
                AttachmentFiles: item.AttachmentFiles,
              });

              const iconUrl =
                item.AttachmentFiles && item.AttachmentFiles.length > 0
                  ? item.AttachmentFiles[0].ServerRelativeUrl
                  : "";

              // Get BusinessUnit text for button
              let businessUnitText = "";
              if (item.BusinessUnit) {
                businessUnitText = Array.isArray(item.BusinessUnit)
                  ? item.BusinessUnit.map((b: any) => b?.Title).filter(Boolean).join(", ")
                  : item.BusinessUnit.Title;
              }

              return (
                <div className="col" key={item.Id}>
                  <div className="card card-style-51">
                    <div className="card-body">
                      {iconUrl && (
                        <img
                          src={iconUrl}
                          alt={item.Title}
                        
                        />
                      )}

                      <h5 className="text-white fw-bold">{item.Title}</h5>

                     <p dangerouslySetInnerHTML={{ __html: item.Description }} />



                      {/* ✅ Button only shows if Link exists */}
                      {item.Link && businessUnitText && (
                        <button
                          className="btn"
                          onClick={() => window.open(item.Link, "_blank")}
                        >
                          {businessUnitText}
                        </button>
                      )}
                    </div>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      </section>
    );
  }
}

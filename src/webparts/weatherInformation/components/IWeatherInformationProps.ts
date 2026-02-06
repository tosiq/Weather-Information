import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IWeatherInformationProps {
  description: string;
  context: WebPartContext;
  siteurl:string;
}

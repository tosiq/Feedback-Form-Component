import { WebPartContext } from "@microsoft/sp-webpart-base";
export interface IFeedbackFormProps {
  description: string;
  context: WebPartContext;
  siteUrl: string;
  spHttpClient:any
}

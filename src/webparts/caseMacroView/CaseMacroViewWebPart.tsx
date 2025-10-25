import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import * as React from 'react';
import * as ReactDOM from 'react-dom';
import { App } from './components/App';
import { setupSP } from './utils/spfx';

export default class CaseMacroViewWebPart extends BaseClientSideWebPart<{}> {
  public async onInit(): Promise<void> { setupSP(this.context); return super.onInit(); }
  public render(): void { ReactDOM.render(<App context={this.context} />, this.domElement); }
  protected onDispose(): void { ReactDOM.unmountComponentAtNode(this.domElement); }
}

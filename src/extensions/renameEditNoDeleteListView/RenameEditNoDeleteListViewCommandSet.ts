import React from 'react';
import ReactDom from 'react-dom';
import { Log } from '@microsoft/sp-core-library';
import {
  BaseListViewCommandSet,
  IListViewCommandSetListViewUpdatedParameters,
  ListViewCommandSetContext,
  ListViewStateChangedEventArgs,
  RowAccessor,
  type Command,
  type IListViewCommandSetExecuteEventParameters,
} from '@microsoft/sp-listview-extensibility';
import toast, { Toaster, ToasterProps } from 'react-hot-toast';
import { Version } from '@microsoft/sp-core-library';
import FileRenamer from './cmps/FileRenamer/FileRenamer.cmp';
import { SPFI } from '@pnp/sp';
import { appConfig } from './config';
import { SPContextService } from '../../SPContextExt.srv';
import { checkEditNoDeletePermission } from './service/fileRename.service';


const { solution } = require('../../../config/package-solution.json');


export interface IRenameEditNoDeleteListViewCommandSetProperties {
  // This is an example; replace with your own properties
  sampleTextOne: string;
  sampleTextTwo: string;
}

const LOG_SOURCE: string = 'RenameEditNoDeleteListViewCommandSet';

export default class RenameEditNoDeleteListViewCommandSet extends BaseListViewCommandSet<IRenameEditNoDeleteListViewCommandSetProperties> {

  private dialogContainer: HTMLDivElement;
  private toasterContainer: HTMLDivElement;
  private sp: SPFI;


  private async initExt() {
    const t0 = performance.now()
    try {
      this.sp = SPContextService.getSPByPath(this.context.pageContext.site.absoluteUrl);
    } catch (error) {
      console.error('onInit error:', error)
    }
    this.dialogContainer = document.body.appendChild(
      document.createElement("div")
    );
    // Initialize the toast container when the extension is loaded
    const container = document.createElement('div');
    document.body.appendChild(container);
    // Render the Toaster (this will allow toasts to show)
    ReactDom.render(React.createElement(Toaster, { position: "top-left", }), container);

    console.log("initExt took " + (performance.now() - t0) + " milliseconds.");
  }


  public onInit(): Promise<void> {
    console.log(solution.name, solution.version);
    SPContextService.initialize(this.context, this.properties);
    Log.info(LOG_SOURCE, 'Initialized ClientListViewCommandSet');
    this.initExt();
    this.dialogContainer = document.body.appendChild(document.createElement("div"));
    this.initToaster();
    return Promise.resolve();
  }

  private initToaster = () => {
    this.toasterContainer = document.body.appendChild(document.createElement("div"));
    const element: React.ReactElement<ToasterProps> = React.createElement(Toaster, {
      position: "top-left",
      reverseOrder: false,
      toastOptions: {
        style: {
          direction: 'rtl',
          textAlign: 'right'
        }
      }
    });
    ReactDom.render(element, this.toasterContainer);
  }

  public async onExecute(event: IListViewCommandSetExecuteEventParameters): Promise<void> {
    switch (event.itemId) {
      case "RENAME_FILE":
        // Check if the user selected exactly one item
        if (event.selectedRows.length === 1) {
          if(event.selectedRows[0].getValueByName('CheckoutUser') === ""){
            this.renderFileRenamer(this.context, event.selectedRows[0]);
          }
          else{
            toast.error('לא ניתן לשנות שם של קובץ שנעול לשימוש')
          }
          // Render the file renamer component.
        }
        break;
      default:
        throw new Error('Unknown command');
    }
  }

  public async onListViewUpdated(event: IListViewCommandSetListViewUpdatedParameters): Promise<void> {
    Log.info(LOG_SOURCE, 'List view updated');
    const renameFileCmd: Command = this.tryGetCommand('RENAME_FILE');
    const selectedRows = event.selectedRows;
    console.log("selectedRows", selectedRows);

    if (renameFileCmd) {
      // Show command if exactly one item is selected

      if (selectedRows?.length === 1) {
        try {
          // Helper function to check EditNoDelete permission, if true, render the file renamer command button.
          const shouldShowButton = await checkEditNoDeletePermission(this.sp, this.context ,selectedRows[0]);
          renameFileCmd.visible = shouldShowButton;
          this.raiseOnChange();
        } 
        // Catch error if there's an issue with the checkEditNoDeletePermission function and set the command bar button to hidden.
        catch (error) {
          console.error("Error checking permissions in onListViewUpdated (renameFileCmd):", error);
          renameFileCmd.visible = false;
        }
      } 
      else {
        renameFileCmd.visible = false;
      }
    }
  }
  private renderFileRenamer(context: ListViewCommandSetContext, selectedItem: RowAccessor): void {
    // Create react element based on the FileRenamer component.
    const element: React.ReactElement = React.createElement(
      FileRenamer,
      {
        context: context,
        selectedItem: selectedItem,
        unMountDialog: this._closeDialogContainer
      }
    );
    this.dialogContainer.setAttribute('dir','rtl !important')
    ReactDom.render(element, this.dialogContainer);
  }

  protected get dataVersion(): Version {
    return Version.parse(solution.version);
  }

  private _closeDialogContainer = () => {
    ReactDom.unmountComponentAtNode(this.dialogContainer!);
  };
}

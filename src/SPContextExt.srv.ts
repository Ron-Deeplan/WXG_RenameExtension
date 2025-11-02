import { ListViewCommandSetContext } from "@microsoft/sp-listview-extensibility";
import { spfi, SPFI, SPFx } from "@pnp/sp";
import { IRenameEditNoDeleteListViewCommandSetProperties } from "./extensions/renameEditNoDeleteListView/RenameEditNoDeleteListViewCommandSet";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/batching";
import "@pnp/sp/files";
import "@pnp/sp/folders";
import "@pnp/sp/fields";
import "@pnp/sp/views";
import "@pnp/sp/content-types";
import "@pnp/sp/site-users/web";
import "@pnp/sp/profiles";
import "@pnp/sp/subscriptions";

// import { graphfi, SPFx as graphSPFx } from "@pnp/graph";
// import { GraphFI } from "@pnp/graph/fi";
// import "@pnp/graph/teams";
// import "@pnp/graph/teams";
// import "@pnp/graph/planner";
// import "@pnp/graph/users";
// import "@pnp/graph/messages";

export class SPContextService {
    private static spfxContext: ListViewCommandSetContext;
    private static sp: SPFI;
    // private static graph: GraphFI;
    private static props: IRenameEditNoDeleteListViewCommandSetProperties;

    private constructor() { }

    public static initialize(context: ListViewCommandSetContext, props: IRenameEditNoDeleteListViewCommandSetProperties): void {
        SPContextService.spfxContext = context;
        SPContextService.props = props;
    }

    public static getContext(): ListViewCommandSetContext {
        if (!SPContextService.spfxContext) {
            throw new Error("SPFx context has not been initialized. Call initialize() first.");
        };

        return SPContextService.spfxContext;
    };

    public static getSP(): SPFI {
        if (!SPContextService.sp) {
            SPContextService.sp = spfi().using(SPFx(SPContextService.spfxContext));
        };

        return SPContextService.sp;
    };

    public static getSPByPath(path: string): SPFI {
        return spfi(path).using(SPFx(SPContextService.spfxContext));
    };

    // public static getGraph(): GraphFI {
    //     if (!SPContextService.graph) {
    //         SPContextService.graph = graphfi().using(graphSPFx(SPContextService.spfxContext));
    //     };

    //     return SPContextService.graph;
    // };

    public static getProps(): IRenameEditNoDeleteListViewCommandSetProperties {
        return SPContextService.props;
    };

    public static isRunningOnLocalhost(): boolean {
        return SPContextService.getContext().isServedFromLocalhost;
    }

}

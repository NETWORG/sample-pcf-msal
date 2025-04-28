import { IInputs, IOutputs } from "./generated/ManifestTypes";

import { Msal1 } from '../../PcfMsal1/PcfMsal1/index';

//We simply extend the initial PCF - since the demo shares the same packages and versions etc. Just override the clientId
export class Msal2 extends Msal1 {
    public clientId = "167cdb75-9845-4d04-a5bc-3c22e332d8cf";

    constructor() {
        super();
    }

    public init(context: ComponentFramework.Context<IInputs>, notifyOutputChanged: () => void, state: ComponentFramework.Dictionary, container: HTMLDivElement): void {
        super.init(context, notifyOutputChanged, state, container);
        // Additional initialization code
    }

    public updateView(context: ComponentFramework.Context<IInputs>): void {
        super.updateView(context);
        // Additional update view logic
    }

    public getOutputs(): IOutputs {
        const outputs = super.getOutputs();
        // Modify or extend outputs
        return outputs;
    }

    public destroy(): void {
        super.destroy();
        // Additional cleanup logic
    }
}

// export class Msal2 implements ComponentFramework.StandardControl<IInputs, IOutputs> {
//     constructor() {
//         // Empty
//     }

//     public init(context: ComponentFramework.Context<IInputs>, notifyOutputChanged: () => void, state: ComponentFramework.Dictionary, container: HTMLDivElement): void {
//         // Add control initialization code
//     }

//     public updateView(context: ComponentFramework.Context<IInputs>): void {
//         // Add code to update control view
//     }

//     public getOutputs(): IOutputs {
//         return {};
//     }

//     public destroy(): void {
//         // Add code to cleanup control if necessary
//     }
// }
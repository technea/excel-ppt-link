/* global Office */

let activeDialog: Office.Dialog | null = null;

export async function getAccessToken(): Promise<string> {
    return new Promise((resolve, reject) => {

        // Close existing dialog if open
        if (activeDialog) {
            activeDialog.close();
            activeDialog = null;
        }

        const dialogUrl = "https://localhost:3000/assets/auth-dialog.html";

        Office.context.ui.displayDialogAsync(
            dialogUrl,
            { height: 60, width: 30 },
            (result) => {
                if (result.status === Office.AsyncResultStatus.Failed) {
                    reject(new Error(result.error.message));
                    return;
                }

                activeDialog = result.value;

                activeDialog.addEventHandler(Office.EventType.DialogMessageReceived, (args: any) => {
                    activeDialog?.close();
                    activeDialog = null;
                    const message = JSON.parse(args.message);
                    if (message.error) {
                        reject(new Error(message.error));
                    } else {
                        resolve(message.token);
                    }
                });

                activeDialog.addEventHandler(Office.EventType.DialogEventReceived, (args: any) => {
                    activeDialog = null;
                    reject(new Error("Dialog closed: " + args.error));
                });
            }
        );
    });
}
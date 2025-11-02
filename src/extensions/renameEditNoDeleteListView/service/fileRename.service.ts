import PAService from "./authService.service";
import { PowerAutomateUrlConfig } from "../config";
import { ListViewCommandSetContext } from "@microsoft/sp-listview-extensibility";
import { PermissionKind } from "@pnp/sp/security";
import { SPFI } from "@pnp/sp";

/**
 * Rename a file or folder using Power Automate flow
 */
export async function FileRenamerService(
    context: ListViewCommandSetContext, 
    selectedItem: any, 
    newFileName: string
): Promise<void> {
    // Initialize Power Automate service
    const paService = new PAService(context, PowerAutomateUrlConfig.fileRenamerUrl);
    // Extract file information from selected item
    const fileRef = selectedItem.getValueByName("FileRef").toString();
    const fileId = selectedItem.getValueByName("ID").toString();
    // IMPORTANT : isFolder is for the decision of the Power automate for the HTTP request URL.
    const isFolder = selectedItem.getValueByName("FSObjType").toString() === "1";

    // Call Power Automate flow to rename the file
    try {
        // Send the manual request to Power automate's Rename flow.
        const response = await paService.post(paService.FILE_RENAMER!, {
            fileName: newFileName,
            fileRef: fileRef,
            fileId: fileId,
            isFolder: isFolder,
        });
        // If response is successful, reload the page.
        if (response.status === 200) {
            window.location.reload();
        }
        if(response.status === 400){
            return response.data;
        }
        if(response.status === 408){
            return response.data;
        }
    } catch (error) {
        console.error("Failed to rename file:", error);
        throw error;
    }
}

// Helper function to check the boolean value of edit & delete permissions.
export async function checkEditNoDeletePermission(sp: SPFI, context: ListViewCommandSetContext, selectedItem: any): Promise<boolean> {
    // Get the ListID and ItemId from the selectedItem to handle both File & Folder items.
    const listId = (context.pageContext.list?.id as any)._guid;
    const itemId = parseInt(selectedItem.getValueByName("ID").toString());
    const itemObj = await sp.web.lists.getById(listId).items.getById(itemId);
    // // Check if there's an option to Edit & Delete the item, return true/false based on EditNoDelete permission.
    const userHasEdit = await itemObj.currentUserHasPermissions(PermissionKind.EditListItems);
    const userHasDelete = await itemObj.currentUserHasPermissions(PermissionKind.DeleteListItems);
    return userHasEdit && !userHasDelete;
}



/**
 * Check if a user has a specific permission
 * Works with both built-in (default) and custom (EditNoDelete) permission groups.
 * 
 * SharePoint permissions are 64-bit values stored as High/Low 32-bit integers
 * This function uses bitwise operations to check if a EditItem or DeleteItem bit is set to it.
 */
export function hasPermission(effectivePermissions: any, permissionKind: PermissionKind): boolean {
    try {
        // SharePoint returns permissions as { High: string, Low: string }
        if (!effectivePermissions || !effectivePermissions.High || !effectivePermissions.Low) {
            console.warn('Invalid permission object:', effectivePermissions);
            return false;
        }

        // Convert High and Low values to numbers
        const high = parseInt(effectivePermissions.High, 10);
        const low = parseInt(effectivePermissions.Low, 10);

        if (isNaN(high) || isNaN(low)) {
            console.error('Failed to parse permission values');
            return false;
        }

        // Use bitwise AND to check if the permission bit is set
        // Most permissions (like Edit and Delete) are in the Low bits
        const permissionValue = Number(permissionKind);
        return (low & permissionValue) !== 0;

    } catch (error) {
        console.error('Error checking permissions:', error);
        return false;
    }
}


/**
 * Validate SharePoint file/folder name according to SharePoint rules
 * Returns specific error message or null if valid
 */
export const validateSPFieldMsg = (value: string): string | null => {
    // Check if empty
    if (!value) {
        return "שם הקובץ לא יכול להיות רק רווחים או ריק.";
    }
    
    // Check if only whitespace
    if (value.trim().length === 0) {
        return "שם הקובץ לא יכול להיות רק רווחים.";
    }
    
    // Check for leading spaces
    if (value.startsWith(' ')) {
        return "שם הקובץ לא יכול להתחיל ברווח.";
    }
    
    // Check for trailing spaces
    if (value.endsWith(' ')) {
        return "שם הקובץ לא יכול להסתיים ברווח.";
    }
    
    // Check minimum length (after trimming)
    if (value.trim().length < 1) {
        return "שם הקובץ חייב להכיל לפחות תו אחד.";
    }
    
    // Check maximum length
    if (value.length > 255) {
        return "שם הקובץ לא יכול לעבור 255 תווים.";
    }
    
    // Check for invalid characters
    // const invalidChars = /[~"#%&*:<>?/\\{|}]/; ?? Is that enough ?? 
    const invalidChars = /["*<>?\\/:|#%&{}~[\]^`]/g;
    if (invalidChars.test(value)) {
        return "שם הקובץ מכיל תווים לא מורשים.";
    }
    
    // Check for periods at start or end
    if (value.startsWith('.')) {
        return "שם הקובץ לא יכול להתחיל בנקודה.";
    }
    
    if (value.endsWith('.')) {
        return "שם הקובץ לא יכול להסתיים בנקודה.";
    }
    
    // All validations passed
    return null;
};
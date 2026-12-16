import React from 'react';
import { BahiSpreadsheetProps, BahiSpreadsheetRef } from './types';
export interface NameBoxFieldHandle {
    setDragLabel: (label: string | null) => void;
}
export declare const BahiSpreadsheet: React.ForwardRefExoticComponent<BahiSpreadsheetProps & React.RefAttributes<BahiSpreadsheetRef>>;

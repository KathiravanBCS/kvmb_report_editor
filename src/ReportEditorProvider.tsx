/** Mantine theme, dialogs and notifications in one, for an app that does not set Mantine up itself. */
import type { ReactNode } from 'react';
import { MantineProvider } from '@mantine/core';
import type { MantineProviderProps } from '@mantine/core';
import { ModalsProvider } from '@mantine/modals';
import { Notifications } from '@mantine/notifications';

export interface ReportEditorProviderProps extends Omit<MantineProviderProps, 'children'> {
    children: ReactNode;
}

export const ReportEditorProvider = ({ children, ...mantine }: ReportEditorProviderProps) => (
    <MantineProvider {...mantine}>
        <ModalsProvider>
            <Notifications />
            {children}
        </ModalsProvider>
    </MantineProvider>
);

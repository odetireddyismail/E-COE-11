import * as React from 'react';
import type { IInsertingDataTestingProps } from './IInsertingDataTestingProps';
import '@pnp/sp/files';
import '@pnp/sp/webs';
import '@pnp/sp/items';
interface IInsertingDataTestingState {
    fullname: string;
    age: string;
    data: any;
}
export default class InsertingDataTesting extends React.Component<IInsertingDataTestingProps, IInsertingDataTestingState> {
    constructor(props: IInsertingDataTestingProps);
    handleChange: (e: React.ChangeEvent<HTMLInputElement>) => void;
    handleSubmit: (e: React.FormEvent<HTMLFormElement>) => Promise<void>;
    componentDidMount(): Promise<void>;
    remove(curr: number): Promise<void>;
    render(): React.ReactElement<IInsertingDataTestingProps>;
}
export {};
//# sourceMappingURL=InsertingDataTesting.d.ts.map
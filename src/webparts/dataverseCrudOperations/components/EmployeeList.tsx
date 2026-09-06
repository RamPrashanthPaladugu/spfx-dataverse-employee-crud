import * as React from 'react';
import {
  DetailsList,
  IColumn,
  SelectionMode,
  SearchBox,
  Dropdown,
  IDropdownOption,
  CommandBarButton,
  Stack,
  Dialog,
  DialogType,
  DialogFooter,
  PrimaryButton,
  DefaultButton,
  Spinner,
  Text
} from '@fluentui/react';
import { IEmployee, DEPARTMENT_OPTIONS, STATUS_OPTIONS } from '../services/DataverseService';

export interface IEmployeeListProps {
  employees: IEmployee[];
  loading: boolean;
  searchText: string;
  departmentFilter?: number;
  statusFilter?: number;
  onSearchTextChange: (value: string) => void;
  onDepartmentFilterChange: (value: number | undefined) => void;
  onStatusFilterChange: (value: number | undefined) => void;
  onAddNew: () => void;
  onEdit: (employee: IEmployee) => void;
  onDelete: (employee: IEmployee) => Promise<void>;
}

const ALL_OPTION: IDropdownOption = { key: 0, text: 'All' };

export const EmployeeList: React.FC<IEmployeeListProps> = (props) => {
  const {
    employees,
    loading,
    searchText,
    departmentFilter,
    statusFilter,
    onSearchTextChange,
    onDepartmentFilterChange,
    onStatusFilterChange,
    onAddNew,
    onEdit,
    onDelete
  } = props;

  const [pendingDelete, setPendingDelete] = React.useState<IEmployee | undefined>(undefined);
  const [deleting, setDeleting] = React.useState(false);

  const columns: IColumn[] = [
    { key: 'name', name: 'Employee Name', fieldName: 'spfx_name', minWidth: 120, maxWidth: 180, isResizable: true },
    { key: 'email', name: 'Email Address', fieldName: 'spfx_email', minWidth: 160, maxWidth: 220, isResizable: true },
    {
      key: 'doj', name: 'Date of Joining', fieldName: 'spfx_dateofjoining', minWidth: 110, maxWidth: 130, isResizable: true,
      onRender: (item: IEmployee) => (item.spfx_dateofjoining ? new Date(item.spfx_dateofjoining).toLocaleDateString() : '')
    },
    {
      key: 'department', name: 'Department', minWidth: 100, maxWidth: 130, isResizable: true,
      onRender: (item: IEmployee) => item.departmentLabel
    },
    {
      key: 'experience', name: 'Years of Experience', fieldName: 'spfx_yearsofexperience', minWidth: 90, maxWidth: 120, isResizable: true
    },
    {
      key: 'status', name: 'Employee Status', minWidth: 90, maxWidth: 110, isResizable: true,
      onRender: (item: IEmployee) => item.statusLabel
    },
    {
      key: 'actions', name: 'Actions', minWidth: 140, maxWidth: 160,
      onRender: (item: IEmployee) => (
        <Stack horizontal tokens={{ childrenGap: 4 }}>
          <CommandBarButton iconProps={{ iconName: 'Edit' }} text="Edit" onClick={() => onEdit(item)} />
          <CommandBarButton iconProps={{ iconName: 'Delete' }} text="Delete" onClick={() => setPendingDelete(item)} />
        </Stack>
      )
    }
  ];

  async function confirmDelete(): Promise<void> {
    if (!pendingDelete) {
      return;
    }
    setDeleting(true);
    try {
      await onDelete(pendingDelete);
      setPendingDelete(undefined);
    } finally {
      setDeleting(false);
    }
  }

  return (
    <Stack tokens={{ childrenGap: 12 }}>
      <Stack horizontal wrap tokens={{ childrenGap: 12 }} verticalAlign="end">
        <Stack.Item grow>
          <SearchBox
            placeholder="Search by name or email"
            value={searchText}
            onChange={(_, v) => onSearchTextChange(v ?? '')}
          />
        </Stack.Item>
        <Dropdown
          placeholder="Filter by department"
          selectedKey={departmentFilter ?? ALL_OPTION.key}
          options={[ALL_OPTION, ...DEPARTMENT_OPTIONS]}
          onChange={(_, option) => onDepartmentFilterChange(option && option.key !== ALL_OPTION.key ? (option.key as number) : undefined)}
          styles={{ root: { minWidth: 160 } }}
        />
        <Dropdown
          placeholder="Filter by status"
          selectedKey={statusFilter ?? ALL_OPTION.key}
          options={[ALL_OPTION, ...STATUS_OPTIONS]}
          onChange={(_, option) => onStatusFilterChange(option && option.key !== ALL_OPTION.key ? (option.key as number) : undefined)}
          styles={{ root: { minWidth: 140 } }}
        />
        <PrimaryButton text="Add Employee" iconProps={{ iconName: 'Add' }} onClick={onAddNew} />
      </Stack>

      {loading && <Spinner label="Loading employees..." />}
      {!loading && employees.length === 0 && <Text>No employees found.</Text>}
      {!loading && employees.length > 0 && (
        <DetailsList
          items={employees}
          columns={columns}
          selectionMode={SelectionMode.none}
          getKey={(item: IEmployee) => item.spfx_employeeid}
        />
      )}

      <Dialog
        hidden={!pendingDelete}
        onDismiss={() => setPendingDelete(undefined)}
        dialogContentProps={{
          type: DialogType.normal,
          title: 'Delete Employee',
          subText: pendingDelete ? `Are you sure you want to delete ${pendingDelete.spfx_name}? This cannot be undone.` : ''
        }}
      >
        <DialogFooter>
          <PrimaryButton text={deleting ? 'Deleting...' : 'Delete'} onClick={() => { confirmDelete().catch(() => undefined); }} disabled={deleting} />
          <DefaultButton text="Cancel" onClick={() => setPendingDelete(undefined)} disabled={deleting} />
        </DialogFooter>
      </Dialog>
    </Stack>
  );
};

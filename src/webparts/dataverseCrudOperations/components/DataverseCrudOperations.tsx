import * as React from 'react';
import { MessageBar, MessageBarType, Stack, Text } from '@fluentui/react';
import styles from './DataverseCrudOperations.module.scss';
import type { IDataverseCrudOperationsProps } from './IDataverseCrudOperationsProps';
import { EmployeeList } from './EmployeeList';
import { EmployeeForm } from './EmployeeForm';
import {
  DataverseService,
  IEmployee,
  IEmployeeInput,
  DEPARTMENT_OPTIONS,
  STATUS_OPTIONS
} from '../services/DataverseService';

const SEARCH_DEBOUNCE_MS = 400;

function findText(options: Array<{ key: number; text: string }>, key: number): string | undefined {
  const match = options.filter((o) => o.key === key);
  return match.length > 0 ? match[0].text : undefined;
}

function withLabels(employee: IEmployee): IEmployee {
  return {
    ...employee,
    departmentLabel: employee.departmentLabel ?? findText(DEPARTMENT_OPTIONS, employee.spfx_department),
    statusLabel: employee.statusLabel ?? findText(STATUS_OPTIONS, employee.spfx_employeestatus)
  };
}

const DataverseCrudOperations: React.FC<IDataverseCrudOperationsProps> = (props) => {
  const { dataverseOrgUrl } = props;
  const service = React.useMemo(
    () => (dataverseOrgUrl ? new DataverseService(props.context, dataverseOrgUrl) : undefined),
    [props.context, dataverseOrgUrl]
  );

  const [employees, setEmployees] = React.useState<IEmployee[]>([]);
  const [loading, setLoading] = React.useState(true);
  const [loadError, setLoadError] = React.useState<string | undefined>(undefined);

  const [searchText, setSearchText] = React.useState('');
  const [departmentFilter, setDepartmentFilter] = React.useState<number | undefined>(undefined);
  const [statusFilter, setStatusFilter] = React.useState<number | undefined>(undefined);

  const [formOpen, setFormOpen] = React.useState(false);
  const [editingEmployee, setEditingEmployee] = React.useState<IEmployee | undefined>(undefined);

  const loadEmployees = React.useCallback(async () => {
    if (!service) {
      return;
    }
    setLoading(true);
    setLoadError(undefined);
    try {
      const results = await service.getEmployees({ searchText, department: departmentFilter, status: statusFilter });
      setEmployees(results.map(withLabels));
    } catch (err) {
      setLoadError(err instanceof Error ? err.message : 'Failed to load employees.');
    } finally {
      setLoading(false);
    }
  }, [service, searchText, departmentFilter, statusFilter]);

  React.useEffect(() => {
    const handle = setTimeout(() => {
      loadEmployees().catch(() => undefined);
    }, SEARCH_DEBOUNCE_MS);
    return () => clearTimeout(handle);
  }, [loadEmployees]);

  function handleAddNew(): void {
    setEditingEmployee(undefined);
    setFormOpen(true);
  }

  function handleEdit(employee: IEmployee): void {
    setEditingEmployee(employee);
    setFormOpen(true);
  }

  async function handleSave(input: IEmployeeInput): Promise<void> {
    if (!service) {
      return;
    }
    if (editingEmployee) {
      await service.updateEmployee(editingEmployee.spfx_employeeid, input);
    } else {
      await service.createEmployee(input);
    }
    setFormOpen(false);
    await loadEmployees();
  }

  async function handleDelete(employee: IEmployee): Promise<void> {
    if (!service) {
      return;
    }
    await service.deleteEmployee(employee.spfx_employeeid);
    await loadEmployees();
  }

  if (!dataverseOrgUrl) {
    return (
      <section className={styles.dataverseCrudOperations}>
        <Stack tokens={{ childrenGap: 16 }}>
          <Text variant="xLarge">Employee Management</Text>
          <MessageBar messageBarType={MessageBarType.info}>
            This web part isn&apos;t connected to a Dataverse environment yet. Edit the web part and set the
            &quot;Dataverse environment URL&quot; property (e.g. https://your-org.crm.dynamics.com) to get started.
          </MessageBar>
        </Stack>
      </section>
    );
  }

  return (
    <section className={styles.dataverseCrudOperations}>
      <Stack tokens={{ childrenGap: 16 }}>
        <Text variant="xLarge">Employee Management</Text>
        {loadError && <MessageBar messageBarType={MessageBarType.error}>{loadError}</MessageBar>}
        <EmployeeList
          employees={employees}
          loading={loading}
          searchText={searchText}
          departmentFilter={departmentFilter}
          statusFilter={statusFilter}
          onSearchTextChange={setSearchText}
          onDepartmentFilterChange={setDepartmentFilter}
          onStatusFilterChange={setStatusFilter}
          onAddNew={handleAddNew}
          onEdit={handleEdit}
          onDelete={handleDelete}
        />
      </Stack>
      <EmployeeForm
        isOpen={formOpen}
        employee={editingEmployee}
        onSave={handleSave}
        onDismiss={() => setFormOpen(false)}
      />
    </section>
  );
};

export default DataverseCrudOperations;

import * as React from 'react';
import {
  Panel,
  PanelType,
  PrimaryButton,
  DefaultButton,
  TextField,
  Dropdown,
  IDropdownOption,
  DatePicker,
  Stack,
  MessageBar,
  MessageBarType
} from '@fluentui/react';
import {
  IEmployee,
  IEmployeeInput,
  DEPARTMENT_OPTIONS,
  STATUS_OPTIONS
} from '../services/DataverseService';

export interface IEmployeeFormProps {
  isOpen: boolean;
  employee?: IEmployee;
  onSave: (input: IEmployeeInput) => Promise<void>;
  onDismiss: () => void;
}

const EMAIL_PATTERN = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

interface IFieldErrors {
  name?: string;
  email?: string;
  dateOfJoining?: string;
  department?: string;
  yearsOfExperience?: string;
  status?: string;
}

export const EmployeeForm: React.FC<IEmployeeFormProps> = (props) => {
  const { isOpen, employee, onSave, onDismiss } = props;
  const isEdit = !!employee;

  const [name, setName] = React.useState('');
  const [email, setEmail] = React.useState('');
  const [dateOfJoining, setDateOfJoining] = React.useState<Date | undefined>(undefined);
  const [department, setDepartment] = React.useState<number | undefined>(undefined);
  const [yearsOfExperience, setYearsOfExperience] = React.useState('');
  const [status, setStatus] = React.useState<number | undefined>(undefined);
  const [errors, setErrors] = React.useState<IFieldErrors>({});
  const [saveError, setSaveError] = React.useState<string | undefined>(undefined);
  const [saving, setSaving] = React.useState(false);

  React.useEffect(() => {
    if (isOpen) {
      setName(employee?.spfx_name ?? '');
      setEmail(employee?.spfx_email ?? '');
      setDateOfJoining(employee?.spfx_dateofjoining ? new Date(employee.spfx_dateofjoining) : undefined);
      setDepartment(employee?.spfx_department);
      setYearsOfExperience(employee?.spfx_yearsofexperience !== undefined ? String(employee.spfx_yearsofexperience) : '');
      setStatus(employee?.spfx_employeestatus);
      setErrors({});
      setSaveError(undefined);
    }
  }, [isOpen, employee]);

  function validate(): IFieldErrors {
    const next: IFieldErrors = {};
    if (!name.trim()) {
      next.name = 'Employee name is required.';
    }
    if (!email.trim()) {
      next.email = 'Email address is required.';
    } else if (!EMAIL_PATTERN.test(email.trim())) {
      next.email = 'Enter a valid email address.';
    }
    if (!dateOfJoining) {
      next.dateOfJoining = 'Date of joining is required.';
    } else if (dateOfJoining.getTime() > Date.now()) {
      next.dateOfJoining = 'Date of joining cannot be in the future.';
    }
    if (!department) {
      next.department = 'Department is required.';
    }
    if (!yearsOfExperience.trim()) {
      next.yearsOfExperience = 'Years of experience is required.';
    } else {
      const num = Number(yearsOfExperience);
      if (isNaN(num) || num < 0 || num > 60) {
        next.yearsOfExperience = 'Enter a number between 0 and 60.';
      }
    }
    if (!status) {
      next.status = 'Employee status is required.';
    }
    return next;
  }

  async function handleSave(): Promise<void> {
    const validationErrors = validate();
    setErrors(validationErrors);
    if (Object.keys(validationErrors).length > 0) {
      return;
    }

    setSaving(true);
    setSaveError(undefined);
    try {
      await onSave({
        spfx_name: name.trim(),
        spfx_email: email.trim(),
        spfx_dateofjoining: (dateOfJoining as Date).toISOString().slice(0, 10),
        spfx_department: department as number,
        spfx_yearsofexperience: Number(yearsOfExperience),
        spfx_employeestatus: status as number
      });
    } catch (err) {
      setSaveError(err instanceof Error ? err.message : 'Failed to save employee.');
    } finally {
      setSaving(false);
    }
  }

  return (
    <Panel
      isOpen={isOpen}
      onDismiss={onDismiss}
      type={PanelType.medium}
      headerText={isEdit ? 'Edit Employee' : 'Add Employee'}
      closeButtonAriaLabel="Close"
      onRenderFooterContent={() => (
        <Stack horizontal tokens={{ childrenGap: 8 }}>
          <PrimaryButton text={saving ? 'Saving...' : 'Save'} onClick={() => { handleSave().catch(() => undefined); }} disabled={saving} />
          <DefaultButton text="Cancel" onClick={onDismiss} disabled={saving} />
        </Stack>
      )}
      isFooterAtBottom
    >
      <Stack tokens={{ childrenGap: 12 }}>
        {saveError && <MessageBar messageBarType={MessageBarType.error}>{saveError}</MessageBar>}
        <TextField
          label="Employee Name"
          required
          value={name}
          onChange={(_, v) => setName(v ?? '')}
          errorMessage={errors.name}
        />
        <TextField
          label="Email Address"
          required
          value={email}
          onChange={(_, v) => setEmail(v ?? '')}
          errorMessage={errors.email}
        />
        <DatePicker
          label="Date of Joining"
          isRequired
          value={dateOfJoining}
          onSelectDate={(d) => setDateOfJoining(d ?? undefined)}
          maxDate={new Date()}
        />
        {errors.dateOfJoining && <MessageBar messageBarType={MessageBarType.severeWarning}>{errors.dateOfJoining}</MessageBar>}
        <Dropdown
          label="Department"
          required
          selectedKey={department}
          options={DEPARTMENT_OPTIONS as IDropdownOption[]}
          onChange={(_, option) => setDepartment(option?.key as number)}
          errorMessage={errors.department}
        />
        <TextField
          label="Years of Experience"
          required
          value={yearsOfExperience}
          onChange={(_, v) => setYearsOfExperience(v ?? '')}
          errorMessage={errors.yearsOfExperience}
        />
        <Dropdown
          label="Employee Status"
          required
          selectedKey={status}
          options={STATUS_OPTIONS as IDropdownOption[]}
          onChange={(_, option) => setStatus(option?.key as number)}
          errorMessage={errors.status}
        />
      </Stack>
    </Panel>
  );
};

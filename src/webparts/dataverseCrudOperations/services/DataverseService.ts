import { AadHttpClient, HttpClientResponse } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';

const ENTITY_SET = 'spfx_employees';

export enum Department {
  HR = 71001,
  Engineering = 71002,
  Sales = 71003,
  Marketing = 71004,
  Finance = 71005,
  IT = 71006,
  Operations = 71007,
  Legal = 71008
}

export enum EmployeeStatus {
  Active = 71101,
  Inactive = 71102
}

export const DEPARTMENT_OPTIONS: Array<{ key: number; text: string }> = [
  { key: Department.HR, text: 'HR' },
  { key: Department.Engineering, text: 'Engineering' },
  { key: Department.Sales, text: 'Sales' },
  { key: Department.Marketing, text: 'Marketing' },
  { key: Department.Finance, text: 'Finance' },
  { key: Department.IT, text: 'IT' },
  { key: Department.Operations, text: 'Operations' },
  { key: Department.Legal, text: 'Legal' }
];

export const STATUS_OPTIONS: Array<{ key: number; text: string }> = [
  { key: EmployeeStatus.Active, text: 'Active' },
  { key: EmployeeStatus.Inactive, text: 'Inactive' }
];

export interface IEmployee {
  spfx_employeeid: string;
  spfx_name: string;
  spfx_email: string;
  spfx_dateofjoining: string; // ISO date, e.g. 2024-01-15
  spfx_department: number;
  spfx_yearsofexperience: number;
  spfx_employeestatus: number;
  departmentLabel?: string;
  statusLabel?: string;
}

export interface IEmployeeInput {
  spfx_name: string;
  spfx_email: string;
  spfx_dateofjoining: string;
  spfx_department: number;
  spfx_yearsofexperience: number;
  spfx_employeestatus: number;
}

export interface IEmployeeFilter {
  searchText?: string;
  department?: number;
  status?: number;
}

const FORMATTED_DEPT = 'spfx_department@OData.Community.Display.V1.FormattedValue';
const FORMATTED_STATUS = 'spfx_employeestatus@OData.Community.Display.V1.FormattedValue';

function escapeODataString(value: string): string {
  return value.replace(/'/g, "''");
}

function toEmployee(raw: Record<string, unknown>): IEmployee {
  return {
    spfx_employeeid: raw.spfx_employeeid as string,
    spfx_name: raw.spfx_name as string,
    spfx_email: raw.spfx_email as string,
    spfx_dateofjoining: raw.spfx_dateofjoining as string,
    spfx_department: raw.spfx_department as number,
    spfx_yearsofexperience: raw.spfx_yearsofexperience as number,
    spfx_employeestatus: raw.spfx_employeestatus as number,
    departmentLabel: raw[FORMATTED_DEPT] as string,
    statusLabel: raw[FORMATTED_STATUS] as string
  };
}

async function throwIfError(response: HttpClientResponse): Promise<void> {
  if (!response.ok) {
    let detail = '';
    try {
      const body = await response.json();
      detail = body?.error?.message || JSON.stringify(body);
    } catch {
      detail = response.statusText;
    }
    throw new Error(`Dataverse request failed (${response.status}): ${detail}`);
  }
}

export class DataverseService {
  private clientPromise: Promise<AadHttpClient>;
  private apiBase: string;

  /**
   * @param context SPFx web part context.
   * @param orgUrl Your Dataverse environment URL, e.g. https://your-org.crm.dynamics.com
   */
  constructor(context: WebPartContext, orgUrl: string) {
    const normalizedOrgUrl = orgUrl.replace(/\/+$/, '');
    this.apiBase = `${normalizedOrgUrl}/api/data/v9.2`;
    this.clientPromise = context.aadHttpClientFactory.getClient(normalizedOrgUrl);
  }

  public async getEmployees(filter?: IEmployeeFilter): Promise<IEmployee[]> {
    const client = await this.clientPromise;

    const filters: string[] = [];
    if (filter?.searchText) {
      const term = escapeODataString(filter.searchText);
      filters.push(`(contains(spfx_name,'${term}') or contains(spfx_email,'${term}'))`);
    }
    if (filter?.department) {
      filters.push(`spfx_department eq ${filter.department}`);
    }
    if (filter?.status) {
      filters.push(`spfx_employeestatus eq ${filter.status}`);
    }

    const query = new URLSearchParams();
    query.set(
      '$select',
      'spfx_employeeid,spfx_name,spfx_email,spfx_dateofjoining,spfx_department,spfx_yearsofexperience,spfx_employeestatus'
    );
    query.set('$orderby', 'spfx_name asc');
    if (filters.length > 0) {
      query.set('$filter', filters.join(' and '));
    }

    const response = await client.get(
      `${this.apiBase}/${ENTITY_SET}?${query.toString()}`,
      AadHttpClient.configurations.v1,
      { headers: { Prefer: 'odata.include-annotations="*"' } }
    );
    await throwIfError(response);
    const body = await response.json();
    return (body.value as Array<Record<string, unknown>>).map(toEmployee);
  }

  public async createEmployee(input: IEmployeeInput): Promise<void> {
    const client = await this.clientPromise;
    const response = await client.post(
      `${this.apiBase}/${ENTITY_SET}`,
      AadHttpClient.configurations.v1,
      {
        headers: { 'Content-type': 'application/json' },
        body: JSON.stringify(input)
      }
    );
    await throwIfError(response);
  }

  public async updateEmployee(id: string, input: IEmployeeInput): Promise<void> {
    const client = await this.clientPromise;
    const response = await client.fetch(
      `${this.apiBase}/${ENTITY_SET}(${id})`,
      AadHttpClient.configurations.v1,
      {
        method: 'PATCH',
        headers: { 'Content-type': 'application/json' },
        body: JSON.stringify(input)
      }
    );
    await throwIfError(response);
  }

  public async deleteEmployee(id: string): Promise<void> {
    const client = await this.clientPromise;
    const response = await client.fetch(
      `${this.apiBase}/${ENTITY_SET}(${id})`,
      AadHttpClient.configurations.v1,
      { method: 'DELETE' }
    );
    await throwIfError(response);
  }
}

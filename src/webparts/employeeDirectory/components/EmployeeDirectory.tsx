import * as React from 'react';
import styles from './EmployeeDirectory.module.scss';
import { IEmployeeDirectoryProps } from './IEmployeeDirectoryProps';
import { useEmployees } from '../hooks/useEmployees';
import { EmployeeCard } from './EmployeeCard';
import { 
  Spinner, 
  SpinnerSize, 
  MessageBar, 
  MessageBarType, 
  SearchBox, 
  Stack 
} from '@fluentui/react';
import { Dropdown, IDropdownOption } from '@fluentui/react';

const EmployeeDirectory: React.FunctionComponent<IEmployeeDirectoryProps> = (props) => {
  // Extraemos searchEmployees de nuestro hook
  const { employees, loading, error, searchEmployees } = useEmployees(props.context);
  const [selectedDept, setSelectedDept] = React.useState<string | undefined>(undefined);
  const [selectedLoc, setSelectedLoc] = React.useState<string | undefined>(undefined);
  const [currentSearch, setCurrentSearch] = React.useState<string>("");

const _onFilterChange = (dept?: string, loc?: string, search?: string): void => {
    // eslint-disable-next-line @typescript-eslint/no-floating-promises
    searchEmployees(search, dept, loc);
};  

  return (
    <div className={styles.employeeDirectory}>
      <h2 style={{ textAlign: 'center' }}>👥 Directorio de Empleados</h2>

      <Stack horizontal tokens={{ childrenGap: 20 }} horizontalAlign="center" style={{ marginBottom: 20, padding: '0 20px' }}>
        {/* 1. ÚNICA CAJA DE BÚSQUEDA */}
        <SearchBox 
          placeholder="Nombre o correo..."
          styles={{ root: { width: 300 } }}
          value={currentSearch}
          onChange={(_, newValue) => setCurrentSearch(newValue || "")}
          onSearch={(val) => _onFilterChange(selectedDept, selectedLoc, val)}
          onClear={() => { setCurrentSearch(""); _onFilterChange(selectedDept, selectedLoc, ""); }}
        />
        
        {/* 2. FILTRO DEPARTAMENTO */}
        <Dropdown
          placeholder="Departamento"
          selectedKey={selectedDept}
          options={[
            { key: '', text: 'Todos los Deptos' },
            { key: 'IT', text: 'IT' },
            { key: 'HR', text: 'Recursos Humanos' }
          ]}
          onChange={(_, opt?: IDropdownOption) => { 
            const val = opt ? (opt.key as string) : "";
            setSelectedDept(val); 
            _onFilterChange(val, selectedLoc, currentSearch); 
          }}
          styles={{ dropdown: { width: 180 } }}
        />

        {/* 3. FILTRO UBICACIÓN */}
        <Dropdown
          placeholder="Ubicación"
          selectedKey={selectedLoc}
          options={[
            { key: '', text: 'Todas las Sedes' },
            { key: 'Madrid', text: 'Madrid' },
            { key: 'Seattle', text: 'Seattle' }
          ]}
          onChange={(_, opt?: IDropdownOption) => { 
            const val = opt ? (opt.key as string) : "";
            setSelectedLoc(val); 
            _onFilterChange(selectedDept, val, currentSearch); 
          }}
          styles={{ dropdown: { width: 180 } }}
        />
      </Stack>

      <hr />

      {error && (
        <MessageBar messageBarType={MessageBarType.error}>
          {error}
        </MessageBar>
      )}

      {loading ? (
        <Stack horizontalAlign="center" styles={{ root: { marginTop: 40 } }}>
          <Spinner size={SpinnerSize.large} label="Consultando a Microsoft Graph..." />
        </Stack>
      ) : (
        <div className={styles.employeeGrid}>
          {employees.length > 0 ? (
            employees.map(item => (
              <EmployeeCard key={item.id} employee={item} />
            ))
          ) : (
            <p style={{ textAlign: 'center' }}>No se encontraron resultados para tu búsqueda.</p>
          )}
        </div>
      )}
    </div>
  );
};

export default EmployeeDirectory;
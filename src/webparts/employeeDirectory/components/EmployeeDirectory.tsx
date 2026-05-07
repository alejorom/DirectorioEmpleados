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
  SearchBox, // <-- Nuevo componente
  Stack 
} from '@fluentui/react';

const EmployeeDirectory: React.FunctionComponent<IEmployeeDirectoryProps> = (props) => {
  // Extraemos searchEmployees de nuestro hook
  const { employees, loading, error, searchEmployees } = useEmployees(props.context);

  // Función que se dispara al escribir o darle a la lupa
  const _onSearch = (newValue: string): void => {
    void searchEmployees(newValue);
  };

  return (
    <div className={styles.employeeDirectory}>
      <h2 style={{ textAlign: 'center' }}>👥 Directorio de Empleados</h2>
      
      {/* Caja de Búsqueda */}
      <div style={{ maxWidth: 400, margin: '0 auto 20px auto' }}>
        <SearchBox
          placeholder="Busca por nombre o correo..."
          onSearch={_onSearch}
          onClear={() => void searchEmployees()}
          onChange={(_, newValue) => {
            // Opcional: Búsqueda en tiempo real si el texto tiene más de 3 letras
            if (newValue && newValue.length > 3) _onSearch(newValue);
            if (!newValue) void searchEmployees();
          }}
        />
      </div>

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
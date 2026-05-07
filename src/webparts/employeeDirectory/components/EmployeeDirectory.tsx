import * as React from 'react';
import styles from './EmployeeDirectory.module.scss';
import { IEmployeeDirectoryProps } from './IEmployeeDirectoryProps';
import { useEmployees } from '../hooks/useEmployees';
import { EmployeeCard } from './EmployeeCard';
import { Spinner, SpinnerSize, MessageBar, MessageBarType, Stack } from '@fluentui/react';

const EmployeeDirectory: React.FunctionComponent<IEmployeeDirectoryProps> = (props) => {
  // 1. Llamamos a nuestro Hook personalizado
  const { employees, loading, error } = useEmployees(props.context);

  return (
    <div className={styles.employeeDirectory}>
      <h2 style={{ textAlign: 'center' }}>👥 Directorio de Empleados</h2>
      <hr />

      {/* 2. Manejo de estado: Error */}
      {error && (
        <MessageBar messageBarType={MessageBarType.error}>
          {error}
        </MessageBar>
      )}

      {/* 3. Manejo de estado: Cargando */}
      {loading ? (
        <Stack horizontalAlign="center" styles={{ root: { marginTop: 40 } }}>
          <Spinner size={SpinnerSize.large} label="Buscando colaboradores..." />
        </Stack>
      ) : (
        /* 4. Renderizado de la lista de empleados */
        <div className={styles.employeeGrid}>
          {employees.length > 0 ? (
            employees.map(item => (
              <EmployeeCard key={item.id} employee={item} />
            ))
          ) : (
            <p style={{ textAlign: 'center' }}>No se encontraron empleados.</p>
          )}
        </div>
      )}
    </div>
  );
};

export default EmployeeDirectory;
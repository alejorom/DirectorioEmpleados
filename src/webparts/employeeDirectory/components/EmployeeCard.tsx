import * as React from 'react';
import { IEmployeeCardProps } from './IEmployeeCardProps';
import { 
  Persona, 
  PersonaSize, 
  DocumentCard, 
  Stack, 
  IconButton,
  Text 
} from '@fluentui/react';
import styles from './EmployeeDirectory.module.scss';

export const EmployeeCard: React.FunctionComponent<IEmployeeCardProps> = (props) => {
  const { employee } = props;

  return (
    <DocumentCard className={styles.employeeCard}>
      <Stack tokens={{ childrenGap: 10 }} styles={{ root: { padding: 20 } }}>
        <Persona
          text={employee.displayName}
          secondaryText={employee.jobTitle}
          tertiaryText={employee.department}
          size={PersonaSize.size72}
          imageUrl={employee.photoUrl}
        />
        
        <Stack horizontal horizontalAlign="center" tokens={{ childrenGap: 15 }}>
          <IconButton 
            iconProps={{ iconName: 'Mail' }} 
            title="Enviar Correo" 
            href={`mailto:${employee.mail}`} 
          />
          <IconButton 
            iconProps={{ iconName: 'TeamsLogo' }} 
            title="Chat en Teams" 
            href={`https://teams.microsoft.com/l/chat/0/0?users=${employee.mail}`}
            target="_blank"
          />
        </Stack>
        
        <Text variant="small" style={{ textAlign: 'center', color: '#605e5c' }}>
          📍 {employee.officeLocation}
        </Text>
      </Stack>
    </DocumentCard>
  );
};
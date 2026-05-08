import { useState, useEffect } from "react";
import { IEmployee } from "../models/IEmployee";
import { GraphService } from "../services/GraphService";
import { WebPartContext } from "@microsoft/sp-webpart-base";

export const useEmployees = (
  context: WebPartContext,
): {
  employees: IEmployee[];
  loading: boolean;
  error: string | undefined;
  searchEmployees: (searchTerm?: string, dept?: string, loc?: string) => Promise<void>
} => {
  const [employees, setEmployees] = useState<IEmployee[]>([]);
  const [loading, setLoading] = useState<boolean>(true);
  const [error, setError] = useState<string | undefined>(undefined);

  const fetchEmployees = async (searchTerm?: string, dept?: string, loc?: string): Promise<void> => {
    try {
      setLoading(true);
      const service = new GraphService(context);
      // Pasamos el término al servicio
      const data = await service.getEmployees(searchTerm, dept, loc);
      setEmployees(data);
      setError(undefined);
    } catch (err) {
      setError("No fue posible cargar los empleados.");
      console.error(err);
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => {
    if (context) {
      void fetchEmployees();
    }
  }, [context]);

  return {
    employees,
    loading,
    error,
    searchEmployees: fetchEmployees // Exponemos la función de búsqueda para la UI
  };
};

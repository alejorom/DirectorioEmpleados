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
  searchEmployees: (
    searchTerm?: string,
    dept?: string,
    loc?: string,
  ) => Promise<void>;
} => {
  const [employees, setEmployees] = useState<IEmployee[]>([]);
  const [loading, setLoading] = useState<boolean>(true);
  const [error, setError] = useState<string | undefined>(undefined);

  const fetchEmployees = async (
    searchTerm?: string,
    dept?: string,
    loc?: string,
  ): Promise<void> => {
    try {
      setLoading(true);
      setError(""); // Reseteamos errores previos

      const service = new GraphService(context);

      // 1. Llamada original al servicio con todos sus parámetros pasados correctamente
      const data = await service.getEmployees(searchTerm, dept, loc);

      if (!data) {
        setEmployees([]);
        return;
      }

      // 2. Tu filtro del cliente para limpiar los "Sin Sede" / "N/A"
      const filteredData = data.filter((emp) => {
        if (!emp.officeLocation) return false;
        const locLower = emp.officeLocation.toLowerCase();
        return !(
          locLower === "n/a" ||
          locLower === "sin sede" ||
          locLower === "sin ubicación" ||
          locLower === "sin ubicacion" ||
          locLower.trim() === ""
        );
      });

      // 3. Inyección asíncrona de fotos respetando tu flujo
      const employeesWithPhotos = await Promise.all(
        filteredData.map(async (emp) => {
          try {
            const photoUrl = await service.getUserPhoto(emp.id);
            // Si el servicio devuelve null, asignamos undefined para que Fluent UI use las iniciales
            return { ...emp, photoUrl: photoUrl || undefined };
          } catch (photoErr) {
            // Si falla la foto de un usuario individual, el flujo no se rompe
            return { ...emp, photoUrl: undefined };
          }
        }),
      );

      // 4. Guardamos el resultado final estructurado en el estado
      setEmployees(employeesWithPhotos);
    } catch (err) {
      console.error("Error en fetchEmployees:", err);
      setError("Error al cargar o procesar la lista de empleados.");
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
    searchEmployees: fetchEmployees, // Exponemos la función de búsqueda para la UI
  };
};

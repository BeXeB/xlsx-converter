import { Injectable } from '@angular/core';
import * as XLSX from 'xlsx';

@Injectable({
  providedIn: 'root'
})
export class XlsxService {

  constructor() { }

  ConvertXlsx(file: File) {
    const reader = new FileReader();

    reader.onload = (e: any) => {
      const binaryData = e.target.result;

      const workbook: XLSX.WorkBook = XLSX.read(binaryData, {
        type: 'binary',
      });

      const sheet: XLSX.Sheet = workbook.Sheets["ttf_áltisk"];
      const range: XLSX.Range = XLSX.utils.decode_range(sheet["!ref"]!);

      const teachers: Teacher[] = [];
      let classNames: Map<number, string> = new Map();

      classNames = this.getClassNames(range, sheet);

      for (let row = 16; row <= range.e.r; row++) {
        const teacherCellAddress = XLSX.utils.encode_cell({ r: row, c: 1});
        const courseCellAddress = XLSX.utils.encode_cell({ r: row, c: 7});
        const teacherCell = sheet[teacherCellAddress];
        const courseCell = sheet[courseCellAddress];

        if (!courseCell) {
          continue;
        }

        let courseName = this.getCourseName(courseCell);
        const course = new Course();
        course.name = courseName;

        const classes = this.getClassesForCourse(row, sheet, classNames);

        course.classes = classes;

        if (teacherCell && courseCell) {
          const teacherName = teacherCell.v.split("/")[0].trim();
          const teacher = new Teacher();
          teacher.name = teacherName;
          teacher.courses.push(course);

          teachers.push(teacher);
        } else if (courseCell) {
          teachers[teachers.length - 1].courses.push(course);
        }
      }

      this.exportNewFile(teachers);
    };


    reader.readAsArrayBuffer(file);
  }

  private getClassNames(range: XLSX.Range, sheet: XLSX.Sheet){
    const classNames: Map<number, string> = new Map();
    let currentClassName = ''

    for (let column = 8; column <= range.e.c; column++) {
      const classNameRow = 8;
      const classTypeRow = 9;

      const classNameCellAddress = XLSX.utils.encode_cell({ r: classNameRow, c: column });
      const classtypeCellAddress = XLSX.utils.encode_cell({ r: classTypeRow, c: column });

      const classNameCell = sheet[classNameCellAddress];
      const classTypeCell = sheet[classtypeCellAddress];

      if (classNameCell) {
        currentClassName = classNameCell.v;
      }

      if (!classTypeCell) {
        continue;
      }

      let currentClassType = classTypeCell.v;

      switch (currentClassType) {
        case "Csop_II":
        case "csoportbontás":
        case "közös":
          continue;

        case "osztály":
          classNames.set(column, currentClassName)
          break;

        default:
          classNames.set(column, `${currentClassName} ${currentClassName} ${currentClassType}`)
          break;
      }
    }

    return classNames;
  }

  private getClassesForCourse(row: number, sheet: XLSX.Sheet, classNames: Map<number, string>): Class[] {
    const classes: Class[] = []

    for (const [column, className] of classNames) {
      const cellAddress = XLSX.utils.encode_cell({ r: row, c: column });

      const cell = sheet[cellAddress];

      if (cell) {
        const newClass = new Class();
        newClass.name = className;
        newClass.hours = Number(cell.v);
        classes.push(newClass);
      }
    }

    return classes;
  }

  private getCourseName(courseCell: any) {
    let courseName = courseCell.v;
    if (courseName.endsWith("A")) {
      courseName = courseName.trim().replace(/\s*A$/, "");
    }
    return courseName;
  }

  private exportNewFile(teachers: Teacher[]) {
    const rows: any[] = [["Osztály", "Csoport", "Tantárgy", "Óraszám", "Tanár", "Túlóra", "TTF óraszám korrekció", "Nemzetiségi óra", "Megbízási szerződéssel ellátott óra óraszáma"]];
    for (const teacher of teachers) {
      for (const course of teacher.courses) {
        for (const c of course.classes) {
          const newRow: any[] = [];
          if(c.name.length > 3) {
            newRow.push("");
            newRow.push(c.name);
          } else {
            newRow.push(c.name);
            newRow.push("");
          }
          newRow.push(course.name);
          newRow.push(c.hours);
          newRow.push(teacher.name);
          newRow.push(0);
          newRow.push("Nem");
          newRow.push("Nem");
          newRow.push(0);
          rows.push(newRow);
        }
      }
    }

    const worksheet = XLSX.utils.aoa_to_sheet(rows);

    for (let i = 2; i <= rows.length; i++) {
      if (worksheet[`D${i}`]) worksheet[`D${i}`].z = "0.0";
      if (worksheet[`F${i}`]) worksheet[`F${i}`].z = "0.00";
      if (worksheet[`I${i}`]) worksheet[`I${i}`].z = "0.00";
    }

    const newWorkbook = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(newWorkbook, worksheet, "Results");

    XLSX.writeFile(newWorkbook, "extracted-data.xlsx");
  }
}
class Teacher {
  name: string = "";
  courses: Course[] = [];
}

class Course {
  name: string = "";
  classes: Class[] = [];
}

class Class {
  name: string = "";
  hours: number = 0;
}

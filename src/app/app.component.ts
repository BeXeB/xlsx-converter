import { Component } from '@angular/core';
import { CommonModule } from '@angular/common';
import { XlsxService } from './services/xlsx.service';

@Component({
  selector: 'app-root',
  standalone: true,
  imports: [CommonModule],
  templateUrl: './app.component.html',
  styleUrl: './app.component.css'
})
export class AppComponent {
  title = 'xlsx-converter';

  constructor(private xlsxService: XlsxService) {}

  file: File | null = null;

  OnFileSelected(event: Event) {
    const element = event.target as HTMLInputElement;
    if (element.files && element.files.length > 0){
      this.file = element.files[0];
    }
  }

  ConvertXlsx(){
    if (this.file) {
      this.xlsxService.ConvertXlsx(this.file);
    }
  }
}

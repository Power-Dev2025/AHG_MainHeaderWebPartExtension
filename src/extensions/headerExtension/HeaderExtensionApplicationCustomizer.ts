//Main Code
import { override } from '@microsoft/decorators';
import {
  BaseApplicationCustomizer,
  PlaceholderName,
} from '@microsoft/sp-application-base';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import './global.scss';
 
interface INavigationItem {
  Title: string;
  ParentMenu?: { Title: string } | null;
  URL?: { Url: string; Description: string };
  Order?: number;
}
 
export interface ICustomHeaderApplicationCustomizerProperties {}
 
export default class CustomHeaderApplicationCustomizer
  extends BaseApplicationCustomizer<ICustomHeaderApplicationCustomizerProperties> {
 
  @override
  public async onInit(): Promise<void> {
    console.log('✅ Custom Header Initializing...');
 
    try {
      // ✅ Step 1: Fetch navigation data
      const apiUrl = `${this.context.pageContext.site.absoluteUrl}/_api/web/lists/getbytitle('Top-Menu')/items?$select=Title,ParentMenu/Title,URL,Order&$orderby=Order asc&$expand=ParentMenu`;
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(apiUrl, SPHttpClient.configurations.v1);
      const data = await response.json();
      const items: INavigationItem[] = data.value || [];
 
      // ✅ Step 2: Filter out null / invalid entries
      const validItems = items.filter(i => i.Title && i.Title.toLowerCase() !== 'null');
 
      // ✅ Step 3: Separate parent & child menus
      const topMenus = validItems.filter(item => !item.ParentMenu);
      const navigationHTML = topMenus.map(top => {
        const subMenus = validItems
          .filter(child => child.ParentMenu && child.ParentMenu.Title === top.Title)
          .sort((a, b) => (a.Order || 0) - (b.Order || 0))
          .map(child => `<a href="${child.URL?.Url || '#'}" class="submenu-link">${child.Title}</a>`)
          .join('');
 
        return `
          <li class="nav-item">
            <a href="${top.URL?.Url || '#'}" class="nav-link">${top.Title}</a>
            ${subMenus ? `<div class="dropMenu">${subMenus}</div>` : ''}
          </li>
        `;
      }).join('');
 
      // ✅ Step 4: Build header HTML
      const headerHTML = `
        <header class="header">
          <div class="logo">
           
            <img src="https://developsg.sharepoint.com/sites/AHL_Intranet/UploadedFiles/AHG-logo.svg" alt="Logo" />
     
          </div>
          <nav class="main-nav">
            <ul>${navigationHTML}</ul>
          </nav>
        </header>
      `;
//  <button class="menu-toggle">&#9776;</button>
      // ✅ Step 5: Inject header
      const placeholderTop = this.context.placeholderProvider.tryCreateContent(PlaceholderName.Top);
      if (placeholderTop) {
        const headerContainer: HTMLElement = document.createElement('div');
        headerContainer.style.paddingBottom = '10px';
        headerContainer.innerHTML = headerHTML;
        placeholderTop.domElement.appendChild(headerContainer);
      }
 
      // ✅ Step 6: Mobile menu toggle
      const toggleButton = document.querySelector('.menu-toggle');
      const navElement = document.querySelector('.main-nav');
      toggleButton?.addEventListener('click', () => {
        navElement?.classList.toggle('show');
      });
 
      // ✅ Step 7: Fix navigation (allow real navigation)
      const navLinks = document.querySelectorAll('nav a');
      navLinks.forEach(link => {
        link.addEventListener('click', (event) => {
          const url = (event.currentTarget as HTMLAnchorElement).getAttribute('href');
          if (url && url !== '#') {
            window.location.href = url; // navigate normally
          }
        });
      });
 
      console.log('✅ Custom Header Loaded Successfully');
      return Promise.resolve();
 
    } catch (error) {
      console.error('❌ Error initializing header:', error);
      return Promise.reject(error);
    }
  }
}

//
// import { override } from '@microsoft/decorators';
// import {
//   BaseApplicationCustomizer,
//   PlaceholderName,
// } from '@microsoft/sp-application-base';
// import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
// import './global.scss';
 
// interface INavigationItem {
//   Title: string;
//   ParentMenu?: { Title: string } | null;
//   URL?: { Url: string; Description: string };
//   Order?: number;
// }
 
// export interface ICustomHeaderApplicationCustomizerProperties {}
 
// export default class CustomHeaderApplicationCustomizer
//   extends BaseApplicationCustomizer<ICustomHeaderApplicationCustomizerProperties> {
 
//   @override
//   public async onInit(): Promise<void> {
//     console.log('✅ Custom Header Initializing...');
 
//     try {
//       // ✅ Step 1: Fetch navigation data
//       const apiUrl = `${this.context.pageContext.site.absoluteUrl}/_api/web/lists/getbytitle('Top-Menu')/items?$select=Title,ParentMenu/Title,URL,Order&$orderby=Order asc&$expand=ParentMenu`;
//       const response: SPHttpClientResponse = await this.context.spHttpClient.get(apiUrl, SPHttpClient.configurations.v1);
//       const data = await response.json();
//       const items: INavigationItem[] = data.value || [];
 
//       // ✅ Step 2: Filter out null / invalid entries
//       const validItems = items.filter(i => i.Title && i.Title.toLowerCase() !== 'null');
 
//       // ✅ Step 3: Separate parent & child menus
//       const topMenus = validItems.filter(item => !item.ParentMenu);
//       const navigationHTML = topMenus.map(top => {
//         const subMenus = validItems
//           .filter(child => child.ParentMenu && child.ParentMenu.Title === top.Title)
//           .sort((a, b) => (a.Order || 0) - (b.Order || 0))
//           .map(child => `<a href="${child.URL?.Url || '#'}" class="submenu-link">${child.Title}</a>`)
//           .join('');
 
//         return `
//           <li class="nav-item">
//             <a href="${top.URL?.Url || '#'}" class="nav-link">${top.Title}</a>
//             ${subMenus ? `<div class="dropMenu">${subMenus}</div>` : ''}
//           </li>
//         `;
//       }).join('');
 
//       // ✅ Step 4: Build header HTML
//       const headerHTML = `
//         <header class="header">
//           <div class="logo">
//             <img src="https://developsg.sharepoint.com/sites/AHL_Intranet/UploadedFiles/AHG-logo.svg" alt="Logo" />
//           </div>
//           <nav class="main-nav">
//             <ul>${navigationHTML}</ul>
//           </nav>
//         </header>
//       `;
 
//       // ✅ Step 5: Inject header
//       const placeholderTop = this.context.placeholderProvider.tryCreateContent(PlaceholderName.Top);
//       if (placeholderTop) {
//         const headerContainer: HTMLElement = document.createElement('div');
//         headerContainer.innerHTML = headerHTML;
//         placeholderTop.domElement.appendChild(headerContainer);
//       }
 
//       // ✅ Step 6: Mobile menu toggle
//       const toggleButton = document.querySelector('.menu-toggle');
//       const navElement = document.querySelector('.main-nav');
//       toggleButton?.addEventListener('click', () => {
//         navElement?.classList.toggle('show');
//       });
 
//       // ✅ Step 7: Fix navigation (allow real navigation)
//       const navLinks = document.querySelectorAll('nav a');
//       navLinks.forEach(link => {
//         link.addEventListener('click', (event) => {
//           const url = (event.currentTarget as HTMLAnchorElement).getAttribute('href');
//           if (url && url !== '#') {
//             window.location.href = url; // navigate normally
//           }
//         });
//       });

//       // ✅ Step 8: Active hub selection
//       this.setupActiveHub(navLinks);
 
//       console.log('✅ Custom Header Loaded Successfully');
//       return Promise.resolve();
 
//     } catch (error) {
//       console.error('❌ Error initializing header:', error);
//       return Promise.reject(error);
//     }
//   }

//   // ✅ New method for handling active selection
//   private setupActiveHub(navLinks: NodeListOf<Element>): void {
//     const links = Array.from(navLinks) as HTMLAnchorElement[];
//     const removeActive = () => links.forEach(link => link.classList.remove('active'));

//     // By default, select Main Hub
//     const defaultHub = links.find(link => link.textContent?.trim().toLowerCase() === 'main hub');
//     removeActive();
//     defaultHub?.classList.add('active');

//     // Click event: remove previous active, set clicked hub
//     links.forEach(link => {
//       link.addEventListener('click', (event) => {
//         removeActive(); // remove previous selection
//         (event.currentTarget as HTMLAnchorElement).classList.add('active');
//       });
//     });
//   }
// }


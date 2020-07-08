Let's create some components from scratch. We start with a 'Page' component, and later on we will make some re-usable components like inputfields, checkboxes etc.

**A view notes:**
* For the examples in this wiki i'm using the HTML/CSS layout that comes with handleview, since this wiki is not about creating a website from scratch.
* I tend to organize my html component templates in a slightly different way than Alain does, and these examples will use my structure.
* Everything is case-sensitive, so if you are typing things over from these tutorials make sure you pay attention to uppercase and lowercase
* I like to use 'camelCase' syntax, and i'm not about to start any arguments about that.
* In VBA i follow Alain's naming conventions ( prefixing Models wit 'm_', Classes with 'c_' etc)
* I assume you have at least some experience with VBA and the difference between classes and modules.

### The HTML template;
Each component must have a HTML template, so let's start with that.
* Create the file "/components/Pages/page.myfirstpage.html"
* paste this html in it;
```
    <component class="flex-grow-1">
      <div class=" p-5">
        <div class="xhv-title">This is my first page./div>
      </div>
    </component>
```
 A few things to notice here:
* A template starts with `<component>` and MUST be on line 1 of the file
* The component tag **will be part of your final html**. So if you need to style it...do it!
> Note: the tag can be named anything you want as long as you don't use official HTML tagnames, so `<pagecomponent>` is also valid )

That's it for the html part...let's go to MS Access

### The VBA Component
* Open the database "HandleView.DevPreview.0.0.1.accdb" and then go to the editor  
* import the class file "c_ComponentTemplate.cls" from the vba folder.
* rename it to "c_Page_MyFirstPage"
* Open the file and make the following changes (it's at the top of the class);
```
   Const COMPONENT_NAME_TYPE As String = "pageMyFirstPage"
   Const TEMPLATE_URL As String = "components\Pages\page.myfirstpage.html"
```
**Make sure the path points to the html template we just created**
* Open the class "xhvComponentFactory"
* In here you'll find a 'Select Case' statement, add the following lines to it 
```
      Select Case UCase(componentName)
        'add line here
       Case "PAGEMYFIRSTPAGE"

```

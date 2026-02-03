# -*- coding: utf-8 -*-
"""
Created on Mon Nov 16 11:13:04 2020

@author: MoranJ
"""

# this file will get a folder of images and an excel file.
# and georeference each image to its specific location by lat and long and kappa

# Import system modules
import os
import pandas as pd
import numpy as np
import utm
import rasterio
from rasterio.transform import Affine
from rasterio.crs import CRS
import scipy.ndimage
import shutil
import csv 

#user changes
########################################################################
# enter directory data here

#folder with images to georeference
image_directory = "/home/yotam/My_Projects/Git/Core_Code/flir_geo/images"
# excel name with picture,x,y,kappa information
input_file_name = "/home/yotam/My_Projects/Git/Core_Code/flir_geo/081121_agamon_flir_rec_1_leg3.csv"
filter_every_n_image = 1 #if you want to take every n image from file TDB
delete_unneeded_images = False # if want to delete folder of not rotated images

##############################################################################


#functions start here: if you didn't write or don't know how to read it => don't edit it!
# copy and edit in diffrent file
def find_image_width_and_length_in_meters(Sw ,Fr,H,imW,imH):

    GSD=(Sw*H*100)/(Fr*imW) #Ground Sampling Distance (centimeters/pixel)
    DW = (GSD*imW)/100
    DH = (GSD*imH)/100
    print(DH,DW)

    return DW/2,DH/2
# end find_image_width_and_length_in_meters
    
# convert and formate csv to xlsx and add lables
def csv_to_xlsx(file_name):
 
    rows=[] 
    # opening the CSV file 
    with open(file_name, mode ='r')as file: 
      # reading the CSV file 
      csvFile = csv.reader(file) 
      for lines in csvFile: 
          row =[]
          row.append(str(lines[0])) # 0-image name
          row.append(float(lines[1]))  #1-lat
          row.append(float(lines[2])) #2-long
          row.append(float(lines[6])) #6- kappa
          rows.append(row)
#    print(rows) 
    
    fields = ["picture", "lat", "long","kappa"]
    df_rows= pd.DataFrame (rows,columns=fields)
    base_name , extention =os.path.splitext(file_name)
    file_output_name= base_name+".xlsx"
#    file_output_name = r'P:\AeroPhoto_2019\Agurim\Agmon\241219\moran_tests\FinalLog999.xlsx'#os.path.join(export_dir,excel_file_name)
    print(file_output_name)
    with pd.ExcelWriter(file_output_name) as writer:
        df_rows.to_excel(writer,'loc',index=False)
    return file_output_name
# end csv_to_xlsx

def create_new_directory(path, directory_name):
   
    new_folder_name = os.path.join(path, directory_name) 
  
    if not os.path.isdir(new_folder_name):
        os.mkdir(new_folder_name)   
        print("Directory '% s' created" % new_folder_name) 
    else:
        print("Directory '% s' already exists" % new_folder_name)    
    return new_folder_name
# end create_new_directory


#create new excel with new colomns of lat and long in meters
def read_excel_DD_return_df_UTM(image_directory,xlsx_file):
    df = pd.read_excel(xlsx_file)
    X = []
    Y = []
    for i in range(0,len(df)):
        LAT,LON,Z,S = utm.from_latlon(df["lat"][i],df["long"][i])
        X = np.append(X,LAT)
        Y = np.append (Y,LON)    
    
    df2=df.assign(POINT_X = X,POINT_Y=Y)
    file_output_name=os.path.join(image_directory,"XY_projected_to_meters1.xlsx")
    with pd.ExcelWriter(file_output_name) as writer:
        df2.to_excel(writer,'loc',index=False)
    return file_output_name,df2


def georeference_raster(input_raster_name,output_raster_name,rotate_raster_name,lat,long,kappa,half_w,half_h):
    
    if not os.path.exists(output_raster_name):
        # Open source raster
        with rasterio.open(input_raster_name) as src:
            img_width = src.width
            img_height = src.height
            data = src.read()
            dtype = src.dtypes[0]
            count = src.count
            
        # Calculate pixel size in meters
        n_m_pixel_w = (half_w*2)/img_width
        n_m_pixel = (half_h*2)/img_height
        
        # Calculate bounds (upper left corner)
        lat_res = lat - half_w
        long_res = long + half_h
        
        # Create geotransform parameters using rasterio Affine transform
        # For standard georeferencing: [pixel_width, 0, left, 0, -pixel_height, top]
        transform = Affine(n_m_pixel_w, 0, lat_res, 0, -n_m_pixel, long_res)
        
        # Set projection (EPSG:32636 - WGS 84 / UTM zone 36N)
        crs = CRS.from_epsg(32636)
        
        # Write georeferenced raster
        with rasterio.open(
            output_raster_name,
            'w',
            driver='GTiff',
            height=img_height,
            width=img_width,
            count=count,
            dtype=dtype,
            crs=crs,
            transform=transform
        ) as dst:
            dst.write(data)
    
    # Rotate the georeferenced raster
    if not os.path.exists(rotate_raster_name):
        with rasterio.open(output_raster_name) as src:
            data = src.read()
            transform = src.transform
            dtype = src.dtypes[0]
            count = src.count
            img_width = src.width
            img_height = src.height
            
            # Rotate the image data (kappa is rotation angle in degrees)
            # scipy.ndimage.rotate rotates counterclockwise, so we negate kappa
            # Use reshape=True to expand bounds like ArcGIS does
            rotated_data_list = []
            for band_idx in range(count):
                rotated_band = scipy.ndimage.rotate(
                    data[band_idx], 
                    -kappa,  # Negative because scipy rotates CCW, but typically kappa is CW
                    reshape=True,  # Expand bounds to fit rotated image
                    order=0,  # Nearest neighbor interpolation
                    mode='constant',
                    cval=0
                )
                rotated_data_list.append(rotated_band)
            
            rotated_data = np.array(rotated_data_list)
            new_height, new_width = rotated_data[0].shape
            
            # Calculate new bounds for the rotated image
            # Use the center of the original georeferenced image bounds
            orig_left = transform.c
            orig_top = transform.f
            orig_right = transform.c + img_width * transform.a
            orig_bottom = transform.f + img_height * transform.e
            
            center_x = (orig_left + orig_right) / 2.0
            center_y = (orig_bottom + orig_top) / 2.0
            
            # Calculate the pixel size (should be similar to original)
            pixel_size_x = abs(transform.a)
            pixel_size_y = abs(transform.e)
            
            # Calculate new bounds - center the rotated image on the center point
            # Upper left corner
            new_left = center_x - (new_width / 2.0) * pixel_size_x
            new_top = center_y + (new_height / 2.0) * pixel_size_y
            
            # Create new transform - NO ROTATION (north-up), just adjusted bounds
            new_transform = Affine(pixel_size_x, 0, new_left, 0, -pixel_size_y, new_top)
            
            # Set NoData value (large float like ArcGIS does)
            nodata_value = np.finfo(np.float32).max
            
            # Write rotated raster with north-up transform (no rotation in transform)
            with rasterio.open(
                rotate_raster_name,
                'w',
                driver='GTiff',
                height=new_height,
                width=new_width,
                count=count,
                dtype=dtype,
                crs=None,  # No CRS like the correct output
                transform=new_transform,
                nodata=nodata_value
            ) as dst:
                dst.write(rotated_data)
# end georeference_raster

class FlirCamera():
    Sw = 10.88 #the sensor width of the camera (millimeters)
    Fr = 24.6 #the focal length of the camera (millimeters)
    H = 100#94 #the flight height (meters)
    imW = 640 # the image width (pixels)
    imH = 480 #the image height (pixels)

#start_georeference_excel_file_rasters
def main(image_directory,input_file_name,filter_every_n_image,delete_unneeded_images):

    directory_geo = "georeferenced_images"
    directory_geo_rotate = "georeferenced_rotated"
    #create new directories
    path_georeferenced_image_folder = create_new_directory(path=image_directory,directory_name=directory_geo)
    path_georeferenced_rotated_image_folder = create_new_directory(path=image_directory,directory_name=directory_geo_rotate)
        
    # in case we get the file with no lables and in csv formate that Or imported.
    # we will convert it to desired form
    if input_file_name.endswith(".csv"):
        xlsx_file = csv_to_xlsx(file_name=input_file_name)
    elif input_file_name.endswith(".xlsx"):
        xlsx_file=input_file_name
    else:
        print("error in input file name.")
        exit(0)
     
    file_output_name,df=read_excel_DD_return_df_UTM(image_directory=image_directory,xlsx_file=xlsx_file)
    
    #find the real area in meters the image captured
    camera = FlirCamera()
    half_w,half_h= find_image_width_and_length_in_meters(Sw=camera.Sw ,Fr=camera.Fr,H=camera.H,imW=camera.imW,imH=camera.imH)
    
    # georeference image and rotate
    for j in range(0,len(df)):
        
        if j==0:
            i=j
        raster_name = df["picture"][i]
        raster_image = os.path.join(image_directory,raster_name)
        if os.path.exists(raster_image):
            lat =df["POINT_X"][i]
            long =df["POINT_Y"][i]
            kappa=df["kappa"][i]
    
            raster_image_geo = os.path.join(path_georeferenced_image_folder,raster_name)
            raster_image_geo_rotate = os.path.join(path_georeferenced_rotated_image_folder,raster_name)
            
            georeference_raster(input_raster_name=raster_image,output_raster_name=raster_image_geo,
                                rotate_raster_name=raster_image_geo_rotate,lat=lat,long=long,kappa=kappa,half_w=half_w,half_h=half_h)
    
        i=i+filter_every_n_image
        
    
    if delete_unneeded_images == True: 
        print("the images without rotate will be removed")
        shutil.rmtree(path_georeferenced_image_folder)
# end start_georeference_excel_file_rasters

# start georeference
if __name__=="__main__":
    main(image_directory,input_file_name,filter_every_n_image,delete_unneeded_images)
